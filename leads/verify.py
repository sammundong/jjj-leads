"""만든 엑셀을 LibreOffice로 계산해 보고, 눈으로 볼 캡처를 만든다. 계약 API를 부르지 않는다.

실행: python -m leads.verify 2026-12-26
필요한 것: LibreOffice(soffice), poppler-utils(pdftoppm), 한글 글꼴. GitHub Actions의 '기업 웹 엑셀 검증' 워크플로가 설치한다.

확인하는 것
- '현장 목록'의 ①, ② 칸이 등록 창과 같은 이름·순서인가
- 모든 줄에 그림, 파일 이름, 이미지 종류가 있고 파일 이름이 zip 안의 파일과 맞는가
- zip의 이미지가 모두 1200×800 jpg이고 1MB 이하인가
- 통화 칸이 비어 있는가(프로그램이 추정값을 넣지 않았는가)
- 수식이 오류 없이 계산되고, 새 엑셀의 모든 줄이 '업체 확인 전'으로 막혀 있는가
캡처는 docs/check/ 에 png로 남긴다.
"""
import shutil
import subprocess
import sys
import tempfile
import zipfile
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageChops, ImageDraw, ImageFont

from openpyxl.utils import get_column_letter

from . import calllist, callsheet, config, site_images
from .run import OUT, ROOT

SHOTS = ROOT / "docs" / "check"


def soffice():
    return shutil.which("soffice") or shutil.which("libreoffice")


def convert(src, out_dir, fmt):
    """LibreOffice로 파일을 바꾼다(xlsx로 바꾸면 수식이 계산된 값이 함께 저장된다)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    profile = (out_dir / "lo_profile").resolve().as_uri()
    done = subprocess.run(
        [soffice(), f"-env:UserInstallation={profile}", "--headless", "--convert-to", fmt,
         "--outdir", str(out_dir), str(src)],
        capture_output=True, text=True, timeout=900,
    )
    out = out_dir / f"{Path(src).stem}.{fmt}"
    if done.returncode != 0 or not out.exists():
        raise RuntimeError(f"LibreOffice 변환 실패: {done.stdout} {done.stderr}")
    return out


def _rows(ws):
    headers = [c.value for c in ws[2]]
    return headers, [dict(zip(headers, ws[r])) for r in range(3, ws.max_row + 1)]


def _is_error(value):
    return isinstance(value, str) and (value.startswith("#") or value.startswith("Err:"))


def check(stamp):
    """문제를 글의 목록으로 돌려준다. 비어 있으면 통과다."""
    problems = []
    path = OUT / f"call_list_{stamp}.xlsx"
    wb = load_workbook(path)
    ws = wb[calllist.SHEET_TITLE]
    headers, rows = _rows(ws)

    def run_of(names):
        start = headers.index(names[0])
        return headers[start:start + len(names)]

    if headers != calllist.SHEET_NAMES:
        problems.append("칸 이름이 calllist.SHEET_NAMES와 다르다")
    if run_of(calllist.PROJECT_FORM) != calllist.PROJECT_FORM:
        problems.append("① 칸의 순서가 등록 창과 다르다")
    post = [h for h in headers[headers.index("모집공고 제목"):headers.index("담당자 전화번호") + 1]
            if h not in calllist.HELPER_COLS]
    if post != calllist.POST_FORM:
        problems.append("② 칸의 순서가 등록 창과 다르다")
    print(f"① {len(calllist.PROJECT_FORM)}칸, ② {len(post)}칸, 현장 {len(rows)}줄")

    with zipfile.ZipFile(OUT / f"images_{stamp}.zip") as archive:
        names = set(archive.namelist())
        biggest = 0
        for name in sorted(names):
            data = archive.read(name)
            biggest = max(biggest, len(data))
            with Image.open(BytesIO(data)) as img:
                if img.format != "JPEG" or img.size != config.SITE_IMAGE_SIZE:
                    problems.append(f"{name}: {img.format} {img.size}")
            if len(data) > config.SITE_IMAGE_MAX_BYTES:
                problems.append(f"{name}: {len(data):,}바이트")
    print(f"zip: 이미지 {len(names)}장, 가장 큰 파일 {biggest:,}바이트")

    picture_col = headers.index("현장 이미지")
    with_picture = {img.anchor._from.row + 1 for img in ws._images if img.anchor._from.col == picture_col}
    blank_cols = set(calllist.FORM_COLS) - set(calllist.HUMAN_DEFAULTS)
    kinds, regions = {}, {}
    for r, row in enumerate(rows, 3):
        if r not in with_picture:
            problems.append(f"{r}행: 그림 없음")
        if row["이미지 파일"].value not in names:
            problems.append(f"{r}행: 이미지 파일 {row['이미지 파일'].value!r}이 zip에 없다")
        kinds[row["이미지 종류"].value] = kinds.get(row["이미지 종류"].value, 0) + 1
        empty = [name for name in calllist.REGION_COLS if row[name].value in (None, "")]
        if empty:
            problems.append(f"{r}행: 지역 칸이 비어 있다 {empty}")
        regions[row["회사 지역"].value] = regions.get(row["회사 지역"].value, 0) + 1
        filled = [name for name in blank_cols if row[name].value is not None]
        if filled:
            problems.append(f"{r}행: 통화 칸에 값이 있다 {filled}")
    print(f"그림이 든 줄 {len(with_picture)}, 이미지 종류 {kinds}")
    print(f"회사 지역별 줄 수(위에서부터): {regions}")
    order = [calllist.REGION_ORDER.index(v) if v in calllist.REGION_ORDER else len(calllist.REGION_ORDER) + (v == calllist.UNKNOWN)
             for v in (row["회사 지역"].value for row in rows)]
    if order != sorted(order):
        problems.append("줄이 회사 지역 순서로 서 있지 않다")
    # 맨 앞은 '시작하기'이고, 지역별 인쇄 시트의 줄을 다 더하면 현장 수와 같다.
    if wb.sheetnames[0] != callsheet.GUIDE_SHEET:
        problems.append(f"맨 앞 시트가 '{callsheet.GUIDE_SHEET}'가 아니다: {wb.sheetnames[0]}")
    paged = {}
    for name in callsheet.REGION_CHOICES[1:]:
        title = callsheet.region_sheet(name)
        if title in wb.sheetnames:
            sheet = wb[title]
            paged[name] = sum(
                1 for r in range(callsheet.PAPER_HEAD + 1, sheet.max_row + 1)
                if sheet.cell(row=r, column=1).value is not None
            )
    print(f"지역별 인쇄 시트의 줄 수: {paged}")
    if sum(paged.values()) != len(rows):
        problems.append(f"지역별 인쇄 시트의 줄을 더하면 {sum(paged.values())}, 현장은 {len(rows)}")
    if set(kinds) != {site_images.AI}:
        problems.append(f"이미지 종류가 모두 '{site_images.AI}'가 아니다: {kinds}")

    with tempfile.TemporaryDirectory() as tmp:
        calc = load_workbook(convert(path, tmp, "xlsx"), data_only=True)
        _, values = _rows(calc[calllist.SHEET_TITLE])
        _, post_values = _rows(calc[callsheet.POST_SHEET])
        summary = [[c.value for c in row] for row in calc[callsheet.SUMMARY_SHEET].iter_rows(min_row=4, max_row=4 + callsheet.SUMMARY_WEEKS)]
    post_values = [row for row in post_values if row["순위"].value is not None]
    if len(post_values) != len(rows):
        problems.append(f"'{callsheet.POST_SHEET}' 줄 수 {len(post_values)} ≠ 현장 {len(rows)}")
    for r, row in enumerate(post_values, 3):
        filled = [name for name in callsheet.HUMAN_COLS if row[name].value not in (None, "")]
        if filled:
            problems.append(f"'{callsheet.POST_SHEET}' {r}행: 사람이 적는 칸에 값이 있다 {filled}")
        for name, key, _, _ in callsheet.POST_COLS:
            if key == callsheet.FORMULA and _is_error(row[name].value):
                problems.append(f"'{callsheet.POST_SHEET}' {r}행 {name}: {row[name].value}")
        if row[callsheet.GO].value not in (None, ""):
            problems.append(f"'{callsheet.POST_SHEET}' {r}행: 통화 전인데 '{row[callsheet.GO].value}'")
    for line in summary:
        if any(_is_error(v) for v in line) or any(v not in (0, None) for v in line[1:]):
            problems.append(f"'{callsheet.SUMMARY_SHEET}': 새 엑셀인데 0이 아니다 {line[1:]}")
    print(f"'{callsheet.PRINT_SHEET}', '{callsheet.POST_SHEET}' {len(post_values)}줄, '{callsheet.SUMMARY_SHEET}' 확인")
    made = [name for name, key, _, _ in calllist.SHEET_COLS if key == calllist.FORMULA]
    states = {}
    for r, row in enumerate(values, 3):
        for name in made:
            if _is_error(row[name].value):
                problems.append(f"{r}행 {name}: {row[name].value}")
        state = row["등록 점검"].value
        states[state] = states.get(state, 0) + 1
        if row["추가 사항"].value != calllist.AI_NOTE:
            problems.append(f"{r}행 추가 사항: {row['추가 사항'].value!r}")
        if row[calllist.EXT_TEXT].value not in (None, ""):
            problems.append(f"{r}행 {calllist.EXT_TEXT}: 확인 전인데 글이 있다")
        if row["모집공고 제목"].value not in (None, ""):
            problems.append(f"{r}행 모집공고 제목: {row['모집공고 제목'].value!r}")
    print(f"LibreOffice로 계산한 등록 점검: {states}")
    if set(states) != {"업체 확인 전"}:
        problems.append(f"새 엑셀의 등록 점검이 모두 '업체 확인 전'이 아니다: {states}")
    return problems


def _trim(path):
    """캡처의 흰 여백을 잘라 낸다."""
    with Image.open(path) as img:
        img = img.convert("RGB")
        box = ImageChops.difference(img, Image.new("RGB", img.size, "#FFFFFF")).getbbox()
        if box:
            pad = 12
            box = (max(box[0] - pad, 0), max(box[1] - pad, 0), min(box[2] + pad, img.width), min(box[3] + pad, img.height))
            img = img.crop(box)
        img.save(path)


def capture(stamp):
    """엑셀을 그림으로 바꿔 docs/check/에 남긴다. 만든 파일의 목록을 돌려준다."""
    SHOTS.mkdir(parents=True, exist_ok=True)
    col = calllist._col
    shots = [
        ("1_first", calllist.SHEET_TITLE, f"A1:{col('체불·산재 명단')}8"),
        ("2_images", calllist.SHEET_TITLE, f"{col('프로젝트명')}1:{col('모집 인원')}8"),
        ("3_check", calllist.SHEET_TITLE, f"{col('일급(원)')}1:{col('출처')}8"),
        ("4_gallery", calllist.GALLERY_SHEET, "A1:E13"),
        ("6_callsheet", callsheet.PRINT_SHEET, f"A1:{get_column_letter(callsheet.PAPER_COLS)}{callsheet.PAPER_HEAD + 4}"),
        ("7_post", callsheet.POST_SHEET, f"A1:{callsheet._col('통화 가능 시간')}8"),
        ("8_post_track", callsheet.POST_SHEET, f"{callsheet._col('확인 문자 문안')}1:{callsheet._col('다시 확인')}8"),
        ("9_summary", callsheet.SUMMARY_SHEET, "A1:G31"),
    ]
    made = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        slim = tmp / "slim.xlsx"
        wb = load_workbook(OUT / f"call_list_{stamp}.xlsx")
        shots.insert(0, ("0_start", callsheet.GUIDE_SHEET, "A1:E40"))
        home = callsheet.region_sheet(calllist.HOME)
        if home in wb.sheetnames:
            shots.append(("10_home", home, f"A1:{get_column_letter(callsheet.PAPER_COLS - 1)}{callsheet.PAPER_HEAD + 4}"))
        del wb[calllist.FULL_SHEET]
        wb.save(slim)
        for name, sheet, area in shots:
            wb = load_workbook(slim)
            wb.active = wb.sheetnames.index(sheet)
            for ws in wb.worksheets:
                ws.sheet_state = "visible" if ws.title == sheet else "hidden"
                ws.sheet_view.tabSelected = ws.title == sheet
            ws = wb[sheet]
            ws.print_title_rows = None
            ws.print_area = area
            ws.page_setup.paperSize = 8  # A3
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 1
            src = tmp / f"{name}.xlsx"
            wb.save(src)
            pdf = convert(src, tmp / name, "pdf")
            png = SHOTS / f"{stamp}_{name}"
            subprocess.run(
                ["pdftoppm", "-png", "-r", "150", "-f", "1", "-l", "1", "-singlefile", str(pdf), str(png)],
                check=True, timeout=300,
            )
            _trim(png.with_suffix(".png"))
            made.append(png.with_suffix(".png"))
    made.append(contact_sheet(stamp))
    return made


def contact_sheet(stamp):
    """예상 이미지를 한 장에 모아 보여 주는 그림(한글 띠가 깨지지 않았는지 눈으로 본다)."""
    with zipfile.ZipFile(OUT / f"images_{stamp}.zip") as archive:
        items = [(name, archive.read(name)) for name in sorted(archive.namelist())]
    per_row, w, h, label = 4, 450, 300, 34
    lines = (len(items) + per_row - 1) // per_row
    sheet = Image.new("RGB", (per_row * (w + 12) + 12, lines * (h + label + 12) + 12), "#FFFFFF")
    draw = ImageDraw.Draw(sheet)
    font = ImageFont.truetype(site_images.font_path(), 20)
    for i, (name, data) in enumerate(items):
        x = 12 + (i % per_row) * (w + 12)
        y = 12 + (i // per_row) * (h + label + 12)
        with Image.open(BytesIO(data)) as img:
            sheet.paste(img.convert("RGB").resize((w, h)), (x, y))
        draw.text((x, y + h + 4), name, font=font, fill="#222222")
    out = SHOTS / f"{stamp}_5_all_images.jpg"
    sheet.save(out, "JPEG", quality=85)
    return out


def main(stamp):
    problems = check(stamp)
    for shot in capture(stamp):
        print(f"캡처: {shot.relative_to(ROOT)}")
    if problems:
        print(f"확인에서 걸린 것 {len(problems)}개")
        for line in problems[:40]:
            print(" -", line)
        return 1
    print("확인 통과")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
