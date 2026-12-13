"""전화 목록: 전체 리드에서 전화할 규모의 공사만 추려 사람이 볼 파일로 만든다."""
from datetime import date

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

from . import config, select

COLS = ["순위", "원청", "현장명", "규모(억원)", "계약일", "발주기관", "출처"]
WIDTHS = [7, 30, 58, 12, 13, 32, 12]
# 통화 기록 칸. 전화번호·담당자 칸은 만들지 않는다.
CALL_COLS = ["통화 상태", "통화일"]
CALL_STATES = ["전화 전", "통화함", "다시 걸기", "제외"]


def candidates(leads, today):
    """금액 범위 안의 리드를 그 안에서 다시 점수 매겨 돌려준다. 원본은 바꾸지 않는다."""
    in_range = [
        dict(x) for x in leads if config.CALL_MIN_WON <= x["규모"] <= config.CALL_MAX_WON
    ]
    return select.score(in_range, today=today)


def _rows(leads):
    return [
        [
            i, x["원청"], x["현장명"], round(x["규모"] / 1e8, 1),
            x["날짜"], x["발주기관"], x["출처"],
        ]
        for i, x in enumerate(leads, 1)
    ]


def _cell(value):
    return " ".join(str(value).split()).replace("|", "\\|")


def to_markdown(chosen, stamp):
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    lines = [
        f"# 전화 목록 {stamp}",
        "",
        f"나라장터 최근 공사계약 중 {low:g}억~{high:g}억 원, {len(chosen)}곳. 한 업체는 한 번만 나온다.",
        "",
        "| " + " | ".join(COLS) + " |",
        "|" + "---|" * len(COLS),
    ]
    for *cells, url in _rows(chosen):
        link = f"[계약 보기](<{url}>)" if url else ""
        lines.append("| " + " | ".join([_cell(c) for c in cells] + [link]) + " |")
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
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    return cell


def _to_date(value):
    try:
        return date.fromisoformat(value)
    except (TypeError, ValueError):
        return value


def _fill_sheet(ws, leads, extra_cols=()):
    headers = COLS + list(extra_cols)
    widths = WIDTHS + [13] * len(extra_cols)
    for col, (name, width) in enumerate(zip(headers, widths), 1):
        cell = _put(ws, 1, col, name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width
    for r, (rank, corp, site, size, day, org, url) in enumerate(_rows(leads), 2):
        for col, value in enumerate([rank, corp, site, size, _to_date(day), org], 1):
            _put(ws, r, col, value)
        ws.cell(row=r, column=4).number_format = "#,##0.0"
        ws.cell(row=r, column=5).number_format = "yyyy-mm-dd"
        if url:
            link = _put(ws, r, 7, "계약 보기")
            link.hyperlink = url
            link.font = Font(color="0563C1", underline="single")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(leads) + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = "1:1"


def write_xlsx(path, chosen, pool):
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
    _fill_sheet(wb.create_sheet(f"전체 {low:g}억~{high:g}억"), pool)
    wb.save(path)


def write(out_dir, stamp, chosen, pool):
    """GitHub에서 볼 표(md)와 엑셀 파일(xlsx)을 쓴다. pool은 금액 범위 안의 전체 리드다."""
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"call_list_{stamp}.md").write_text(
        to_markdown(chosen, stamp), encoding="utf-8"
    )
    write_xlsx(out_dir / f"call_list_{stamp}.xlsx", chosen, pool)
