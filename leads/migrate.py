"""이미 만든 엑셀(output/call_list_날짜.xlsx)을 새 양식으로 옮긴다. 계약 API를 부르지 않는다.

실행: python -m leads.migrate 2026-12-26

저장분(leads_날짜.json)은 점수 상위 일부라서 그것으로 다시 만들면 현장이 줄어든다.
그래서 엑셀의 '현장 목록' 줄을 그대로 읽어 새 칸에 옮기고, '전체(참고)' 시트도 그대로 옮긴다.
공공데이터 칸의 값과 '계약 보기' 링크가 옮기기 전과 같은지 확인한 뒤에만 파일을 바꾼다.
홈페이지 칸에 이메일 주소가 들어 있으면 그 값은 비운다.
"""
import sys
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from . import calllist
from .run import OUT

# 옮기기 전과 같아야 하는 칸(프로그램이 공공데이터로 채운 칸).
PUBLIC_COLS = [
    name for name, key, _, group in calllist.SHEET_COLS
    if key and key not in calllist._PROGRAM_KEYS and group != calllist.CALC
]


def _plain(value):
    if isinstance(value, datetime):
        return value.date()
    return "" if value is None else value


def read_rows(ws):
    """'현장 목록' 시트를 [{칸 이름: 값, "출처": 링크}]로 읽는다. 2행이 열 이름, 3행부터 자료다."""
    headers = [c.value for c in ws[2]]
    rows = []
    for r in range(3, ws.max_row + 1):
        cells = dict(zip(headers, ws[r]))
        if cells["순위"].value is None:
            continue
        row = {name: _plain(cells[name].value) for name in PUBLIC_COLS if name in cells}
        link = cells["출처"].hyperlink
        row["출처"] = link.target if link is not None else ""
        rows.append(row)
    return rows


def main(stamp):
    path = OUT / f"call_list_{stamp}.xlsx"
    old = load_workbook(path)
    before = read_rows(old[calllist.SHEET_TITLE])
    # 회사 주소의 지역 순서로 줄을 세운다. 아래 비교도 이 순서로 한다.
    before = [lead["_표시"] for lead in calllist.region_first([{"_표시": row} for row in before])]
    counts = {}
    for row in before:
        name = calllist.region_group(calllist.split_region(row.get("회사 주소"))[0])
        counts[name] = counts.get(name, 0) + 1
    print(f"줄 순서: {calllist.REGION_FIRST_NAME}. 회사 지역별 줄 수 {counts}")
    missing = [name for name in PUBLIC_COLS if name not in before[0]]
    if missing:
        print(f"옮길 엑셀에 없는 칸: {missing}")
        return 1

    emails = [row["회사(원청)"] for row in before if "@" in str(row["홈페이지"])]
    chosen = [{"_표시": dict(row, 홈페이지=calllist.no_email(row["홈페이지"]))} for row in before]

    with tempfile.TemporaryDirectory() as tmp:
        new_path = Path(tmp) / path.name
        pictures, gallery = calllist.write_xlsx(
            new_path, chosen, [], full_from=old[calllist.FULL_SHEET],
        )
        new = load_workbook(new_path)
        after = read_rows(new[calllist.SHEET_TITLE])
        wrong = []
        if len(after) != len(before):
            wrong.append(f"줄 수 {len(before)} → {len(after)}")
        for i, (a, b) in enumerate(zip(before, after), 1):
            for name in PUBLIC_COLS + ["출처"]:
                want = calllist.no_email(a[name]) if name == "홈페이지" else a[name]
                if want != b[name]:
                    wrong.append(f"{i}번째 줄 {name}: {want!r} → {b[name]!r}")
        full_a, full_b = old[calllist.FULL_SHEET], new[calllist.FULL_SHEET]
        if full_a.max_row != full_b.max_row:
            wrong.append(f"전체(참고) 줄 수 {full_a.max_row} → {full_b.max_row}")
        else:
            for row_a in full_a.iter_rows():
                for a in row_a:
                    b = full_b.cell(row=a.row, column=a.column)
                    link_a = a.hyperlink.target if a.hyperlink is not None else None
                    link_b = b.hyperlink.target if b.hyperlink is not None else None
                    if _plain(a.value) != _plain(b.value) or link_a != link_b:
                        wrong.append(f"전체(참고) {a.coordinate}: {a.value!r} → {b.value!r}")
                        break
                if len(wrong) > 20:
                    break
        if wrong:
            print("옮긴 값이 다르다. 파일을 바꾸지 않았다.")
            for line in wrong[:20]:
                print(" -", line)
            return 1
        path.write_bytes(new_path.read_bytes())
        full_rows = full_b.max_row - 1

    summary = calllist.pack_images(OUT, stamp, pictures, gallery)
    print(f"옮김: 현장 목록 {len(after)}줄, 전체(참고) {full_rows}줄. 공공데이터 칸과 링크는 옮기기 전과 같다.")
    print(f"홈페이지 칸에서 이메일을 비운 회사 {len(emails)}곳: {', '.join(emails)}")
    print(
        f"현장 이미지: {summary['그림 줄']}줄에 그림, images_{stamp}.zip에 {summary['이미지']}장, "
        f"업체 사진 {summary['업체 사진']}줄"
    )
    print(f"파일: output/call_list_{stamp}.xlsx, output/images_{stamp}.zip")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
