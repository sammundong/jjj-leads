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
    ("규모(억원)", "규모", 11),
    ("계약구분", "계약구분", 10),
    ("공종", "공종", 20),
    ("착공일", "착공일", 12),
    ("준공일", "준공일", 12),
    ("계약일", "날짜", 12),
    ("수요기관", "수요기관", 28),
    ("발주기관", "발주기관", 28),
    ("계약방법", "계약방법", 11),
]
COLS = ["순위"] + [name for name, _, _ in FIELDS] + ["출처"]
MD_KEYS = ["원청", "현장명", "지역", "규모", "계약구분", "공종", "착공일", "준공일"]
DATE_KEYS = {"착공일", "준공일", "날짜"}
# 통화 기록 칸. 전화번호·담당자 칸은 만들지 않는다.
CALL_COLS = ["통화 상태", "통화일"]
CALL_STATES = ["전화 전", "통화함", "다시 걸기", "제외"]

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
    _fill_sheet(ws, chosen, CALL_COLS)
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
    wb.save(path)


def write(out_dir, stamp, chosen, pool, everything):
    """GitHub에서 볼 표(md)와 엑셀 파일(xlsx)을 쓴다.

    chosen은 전화할 곳, pool은 금액 범위 안의 리드, everything은 금액 제한 없는 전체다.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"call_list_{stamp}.md").write_text(
        to_markdown(chosen, stamp), encoding="utf-8"
    )
    write_xlsx(out_dir / f"call_list_{stamp}.xlsx", chosen, pool, everything)
