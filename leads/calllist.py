"""전화 목록: 리드를 사람이 볼 파일(엑셀, 표)로 만든다."""
from datetime import date

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

from . import config, select

# (열 이름, 리드 키, 엑셀 열 너비)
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
MD_KEYS = [
    "원청", "현장명", "지역", "현장지역", "규모", "계약구분", "공종",
    "착공일", "준공일", "하루인원", "직종",
]
DATE_KEYS = {"착공일", "준공일", "날짜"}
# 통화 기록 칸. 전화번호는 수집하지 않으므로 이 시트에는 넣지 않는다.
CALL_COLS = ["통화 상태", "통화일"]
CALL_STATES = ["전화 전", "통화함", "다시 걸기", "제외"]
# 전화 목록 시트 끝에 붙는 회사 정보 (열 이름, 리드 키, 너비). 회사 대표번호만 들어간다.
CORP_COLS = [("기업 전화번호", "기업전화", 16), ("회사 주소", "회사주소", 40), ("홈페이지", "홈페이지", 28)]

# 직직직 등록 초안 시트: (열 이름, 리드 키 또는 None, 너비). None은 사람이 채우는 칸이다.
DRAFT_TITLE = "직직직 공고 초안"
DRAFT_STATES = ["미확인", "확인됨", "등록함", "등록 안 함"]
# 한 줄이 공고 하나다: 현장 × 직종 × 근무 기간. 날짜마다 인원이 다르면 줄을 복사해 날짜를 나눈다.
# 칸은 사용자가 알려 준 직직직 공고 양식(2026-12-13)을 따른다. 양식이 바뀌면 이 목록만 고친다.
# 담당자·전화번호 칸은 통화에서 들은 것을 사람이 적는 칸이다. 이 프로그램은 절대 채우지 않는다.
DRAFT_COLS = [
    ("현장명", "현장명", 50),
    ("회사(원청)", "원청", 28),
    ("근무 위치", "현장위치", 18),
    ("직종", "직종하나", 14),
    ("근무일 시작", None, 13),
    ("근무일 종료", None, 13),
    ("근무 시간", None, 14),
    ("모집 인원", None, 10),
    ("일급(원)", None, 12),
    ("지급일", None, 13),
    ("픽업서비스", None, 11),
    ("식사", None, 9),
    ("주차", None, 9),
    ("준비물", None, 22),
    ("추가사항", None, 30),
    ("담당자 이름", None, 14),
    ("담당자 전화번호", None, 16),
    ("기업 전화번호", "기업전화", 16),  # corp_phones.csv에 있으면 채워진다
    ("업체 확인", None, 12),
    ("참고: 현장 하루 인원(추정)", "하루인원", 14),
    ("참고: 착공일", "착공일", 12),
    ("참고: 준공일", "준공일", 12),
    ("출처", None, 12),
]
DRAFT_DATE_COLS = {"근무일 시작", "근무일 종료", "지급일"}
DRAFT_YESNO_COLS = ["픽업서비스", "식사", "주차"]
DRAFT_YESNO = ["제공", "미제공"]

_WRAP = Alignment(vertical="center", wrap_text=True)
_LINK = Font(color="0563C1", underline="single")


def candidates(leads, today):
    """금액 범위 안의 리드를 그 안에서 다시 점수 매겨 돌려준다. 원본은 바꾸지 않는다."""
    in_range = [
        dict(x) for x in leads if config.CALL_MIN_WON <= x["규모"] <= config.CALL_MAX_WON
    ]
    return select.score(in_range, today=today)


def _value(lead, key):
    if key == "규모":
        return round(lead["규모"] / 1e8, 1)
    return lead.get(key, "")


def _cell(value):
    return " ".join(str(value).split()).replace("|", "\\|")


def to_markdown(chosen, stamp):
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    names = {key: name for name, key, _ in FIELDS}
    header = ["순위"] + [names[k] for k in MD_KEYS] + ["출처"]
    lines = [
        f"# 전화 목록 {stamp}",
        "",
        f"나라장터 최근 공사계약 중 {low:g}억~{high:g}억 원, {len(chosen)}곳. 한 업체는 한 번만 나온다.",
        "",
        "| " + " | ".join(header) + " |",
        "|" + "---|" * len(header),
    ]
    for i, x in enumerate(chosen, 1):
        url = x.get("출처")
        link = f"[계약 보기](<{url}>)" if url else ""
        cells = [_cell(i)] + [_cell(_value(x, k)) for k in MD_KEYS] + [link]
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


def _fill_sheet(ws, leads, extra_cols=()):
    headers = COLS + list(extra_cols)
    widths = [7] + [w for _, _, w in FIELDS] + [12] + [13] * len(extra_cols)
    for col, (name, width) in enumerate(zip(headers, widths), 1):
        cell = _put(ws, 1, col, name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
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
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(leads) + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = "1:1"


def write_xlsx(path, chosen, pool, everything):
    wb = Workbook()
    ws = wb.active
    ws.title = "전화 목록"
    _fill_sheet(ws, chosen, CALL_COLS + [name for name, _, _ in CORP_COLS])
    first_corp = len(COLS) + len(CALL_COLS) + 1
    for i, (_, key, width) in enumerate(CORP_COLS):
        ws.column_dimensions[get_column_letter(first_corp + i)].width = width
        for r, lead in enumerate(chosen, 2):
            if lead.get(key):
                _put(ws, r, first_corp + i, lead[key])
    if chosen:
        last = len(chosen) + 1
        state_col = len(COLS) + 1
        letter = get_column_letter(state_col)
        states = DataValidation(type="list", formula1='"' + ",".join(CALL_STATES) + '"')
        ws.add_data_validation(states)
        states.add(f"{letter}2:{letter}{last}")
        for r in range(2, last + 1):
            _put(ws, r, state_col, CALL_STATES[0])
            ws.cell(row=r, column=state_col + 1).number_format = "yyyy-mm-dd"
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    _fill_sheet(wb.create_sheet(f"{low:g}억~{high:g}억"), pool)
    _fill_sheet(wb.create_sheet("전체"), everything)
    _draft_sheet(wb.create_sheet(DRAFT_TITLE), chosen)
    _notes_sheet(wb.create_sheet("설명"))
    wb.save(path)


def _header(ws, names, widths):
    for col, (name, width) in enumerate(zip(names, widths), 1):
        cell = _put(ws, 1, col, name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width


def _draft_sheet(ws, chosen):
    """직직직에 현장을 올리기 전에 채울 초안. 추정값과 업체가 확인해 준 값을 나눠 적는다."""
    _header(ws, [name for name, _, _ in DRAFT_COLS], [w for _, _, w in DRAFT_COLS])
    names = [name for name, _, _ in DRAFT_COLS]
    state_col = names.index("업체 확인") + 1
    rows = [
        (lead, trade.strip())
        for lead in chosen
        for trade in (lead.get("직종") or "보통인부").split(",")
    ]
    for r, (lead, trade) in enumerate(rows, 2):
        for col, (name, key, _) in enumerate(DRAFT_COLS, 1):
            if name == "업체 확인":
                _put(ws, r, col, DRAFT_STATES[0])
            elif name == "출처":
                if lead.get("출처"):
                    link = _put(ws, r, col, "계약 보기")
                    link.hyperlink = lead["출처"]
                    link.font = _LINK
            elif key == "현장위치":
                _put(ws, r, col, lead.get("현장지역") or lead.get("지역") or "")
            elif key == "직종하나":
                _put(ws, r, col, trade)
            elif key in DATE_KEYS:
                _put(ws, r, col, _to_date(lead.get(key, ""))).number_format = "yyyy-mm-dd"
            elif key:
                if lead.get(key, "") != "":
                    _put(ws, r, col, lead[key])
            elif name in DRAFT_DATE_COLS:
                ws.cell(row=r, column=col).number_format = "yyyy-mm-dd"
    if rows:
        # 줄을 복사해 늘려도 드롭다운이 따라오게 넉넉히 잡는다.
        last = len(rows) + 500
        letter = get_column_letter(state_col)
        states = DataValidation(type="list", formula1='"' + ",".join(DRAFT_STATES) + '"')
        ws.add_data_validation(states)
        states.add(f"{letter}2:{letter}{last}")
        yesno = DataValidation(type="list", formula1='"' + ",".join(DRAFT_YESNO) + '"')
        ws.add_data_validation(yesno)
        for name in DRAFT_YESNO_COLS:
            letter = get_column_letter(names.index(name) + 1)
            yesno.add(f"{letter}2:{letter}{last}")
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(DRAFT_COLS))}{len(rows) + 1}"


def _notes_sheet(ws):
    ws.column_dimensions["A"].width = 120
    for r, line in enumerate(notes(), 1):
        _put(ws, r, 1, line)


def notes():
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    return [
        "이 파일의 숫자가 어디서 왔는지",
        "",
        "출처: 공공데이터포털 조달청 나라장터 계약정보서비스(공사). 개인 이름과 개인 전화번호는 받지 않는다.",
        "기업 전화번호, 회사 주소, 홈페이지: 회사 대표 정보다. 조달업체 기본정보 API나 회사 공식 홈페이지에서 확인한 값이며, 없으면 비어 있다.",
        f"전화 목록: {low:g}억~{high:g}억 원 공사에서 규모와 최근성으로 고른 곳. 한 업체는 한 번만 나온다.",
        "지역(추정): 수요기관·발주기관 이름에서 짐작한 시도. 실제 현장과 다를 수 있다.",
        f"현장지역, 업종: 계약별 공사서비스정보에서 받은 값. 점수 높은 {config.SITE_INFO_MAX}건만 조회하며, 정보가 없는 계약은 비어 있다.",
        "",
        "필요 인력은 공공 API에 없어서 아래처럼 계산한 추정이다.",
        f"연인원(추정) = 계약금액 ÷ 1.1 × 노무비율 {config.LABOR_RATE:.0%} ÷ 하루 평균 노임 {config.AVG_DAILY_WAGE:,}원",
        f"하루 인원(추정) = 연인원 ÷ (착공일~준공일 달력일수 × 작업일 비율 {config.WORKDAY_RATIO:.2f})",
        "필요 직종(추정) = 공종·업종·현장명에 나오는 말로 짐작한 직종.",
        "장기계속공사는 총 계약금액과 총 준공일로 계산하므로 이번 차수의 실제 인원과 다를 수 있다.",
        "",
        f"'{DRAFT_TITLE}' 시트 쓰는 법",
        "한 줄이 공고 하나다(현장 × 직종 × 근무 기간). 직종은 추정으로 미리 넣었고, 나머지는 통화에서 듣고 채운다.",
        "날짜마다 필요한 인원이 다르면 줄을 복사해 근무일 시작·종료를 나눠 적는다. 필요 없는 직종 줄은 지운다.",
        "날짜별 인원은 공공 데이터에 없다. 회사의 현장 담당자에게 물어야만 알 수 있다.",
        "근무 위치는 지역까지만 미리 들어 있다. 실제 집합 장소는 통화에서 확인해 고쳐 적는다.",
        "담당자 이름·전화번호, 기업 전화번호는 직접 찾거나 통화에서 들은 것만 적는다. 이 칸을 채운 파일은 GitHub에 올리지 않는다.",
        "'업체 확인'이 '확인됨'인 줄만 직직직에 올린다. 업체가 요청하지 않은 인원을 구인 글로 올리면 거짓 구인광고가 될 수 있다.",
    ]


def write(out_dir, stamp, chosen, pool, everything):
    """GitHub에서 볼 표(md)와 엑셀 파일(xlsx)을 쓴다.

    chosen은 전화할 곳, pool은 금액 범위 안의 리드, everything은 금액 제한 없는 전체다.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"call_list_{stamp}.md").write_text(
        to_markdown(chosen, stamp), encoding="utf-8"
    )
    write_xlsx(out_dir / f"call_list_{stamp}.xlsx", chosen, pool, everything)
