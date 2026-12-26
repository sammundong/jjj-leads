"""현장 목록: 리드를 사람이 볼 파일(엑셀, 표)로 만든다.

엑셀의 첫 시트 '현장 목록' 한 장에 다 모은다. 한 줄이 현장 하나다.
칸의 이름과 순서는 직직직 기업 웹(company.3jik.com)의 '새 프로젝트 등록'과
'새 모집공고 등록' 창을 따른다(2026-12-26에 화면에서 확인). 등록 창을 위에서 아래로 보면서
엑셀을 왼쪽에서 오른쪽으로 복사하면 등록이 끝나야 한다. 사진(현장 이미지)도 같은 줄에 있다.

색을 칠한 칸은 통화 후 사람이 채운다. 프로그램은 그 칸에 추정값을 넣지 않는다.
연두색 칸은 다른 칸의 값으로 만드는 수식이고, 사람이 고쳐 써도 된다.
'등록 점검' 칸은 필수 칸과 법 점검이 끝난 줄에만 '등록 가능'을 보여 준다.
"""
import tempfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.drawing.image import Image as SheetImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

from . import config, region, select, site_images

SHEET_TITLE = "현장 목록"
FULL_SHEET = "전체(참고)"
NOTES_SHEET = "설명"
TRADE_SHEET = "직종목록"
GALLERY_SHEET = "이미지 모음"
AUTO = "현장 정보 (공공데이터)"
CALL = "통화 기록"
PROJECT = "① 직직직 새 프로젝트 등록"
POST = "② 직직직 새 모집공고 등록 (통화 후 채움)"
CHECK = "③ 등록 전 점검"
EXT = "④ 관리자 웹 외부 공고에 붙일 글"
EXT_TEXT = "외부 공고 원문"
REF = "참고"
CALC = "계산용 (고치지 않는다)"
_GROUP_COLOR = {
    AUTO: "1F4E78", CALL: "7F6000", PROJECT: "375623", POST: "C55A11", CHECK: "7030A0", EXT: "0B5394",
    REF: "595959", CALC: "7F7F7F",
}

CALL_STATES = ["전화 전", "통화함", "다시 걸기", "제외"]
CHECK_STATES = ["미확인", "확인됨", "등록함", "등록 안 함"]
CONSENT_STATES = ["미확인", "동의함"]
YESNO = ["제공", "미제공"]
READY = "등록 가능"
ACCOUNT_OK = "관리자 계정"  # 2026-12-26 사용자 결정: 공고는 직직직 관리자 계정에서 올린다(기업이 올리지 않는다)
BIZ_OK = "계속사업자"
LIST_OK = "두 명단에 없음"
GENERAL_LABOR = "보통인부"
GENERAL_LABOR_NOTE = "보통인부 자리는 인력사무소 배치로만 채워집니다(개인 지원·스카우트 불가)"
AI_NOTE = "현장 이미지는 AI로 만든 예상 이미지이며 실제 현장과 다를 수 있습니다"

# 직직직 '새 모집공고 등록'의 세부 직종 목록(2026-12-20 화면, 12-26에 다시 봄). 화면이 바뀌면 여기만 고친다.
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

# 사람이 고르는 칸의 선택지. 직직직 화면의 버튼과 같다(통화 기록 묶음은 올려도 되는지 판단하는 칸이다).
DROPDOWNS = {
    "통화 상태": CALL_STATES,
    "업체 확인": CHECK_STATES,
    "게재 동의": CONSENT_STATES,
    "동의 방법": ["문자", "이메일", "서면", "전화(메모 남김)"],
    "등록할 계정": [ACCOUNT_OK, "미정"],
    "번호 공개 동의": ["동의함", "미확인"],
    "사업자 상태": [BIZ_OK, "휴업·폐업", "미확인"],
    "체불·산재 명단": [LIST_OK, "명단에 있음", "미확인"],
    "이미지 종류": site_images.KINDS,
    "채용 유형": ["개인", "팀"],
    "타 팀 합류 허용": ["허용", "불허"],
    "임금 지급일시": ["일급", "주급", "월급"],
    "픽업서비스": YESNO,
    "식사": YESNO,
    "주차": ["무료", "유료", "불가"],
}

# 계산용 칸의 이름. '등록 점검' 수식이 너무 길어지지 않게 나눠 둔 것이다.
C_BLANK = "빈칸(계산)"
C_BIZ = "사업자번호(계산)"
C_START = "시작 분(계산)"
C_END = "종료 분(계산)"
C_SPAN = "근무 분(계산)"
C_FIRST = "작업일 첫날(계산)"
C_LAST = "작업일 끝날(계산)"
C_HOURLY = "최저 시급(계산)"
C_FLOOR = "최저 일급(계산)"
C_BANNED = "쓰지 않는 말(계산)"
C_EXTRA = "추가 사항(계산)"
C_TEXT1 = "원문 앞(계산)"
C_TEXT2 = "원문 뒤(계산)"
# 외부 공고에는 현장 이미지를 올리지 않으므로, 이미지 점검에만 걸린 줄도 원문을 만든다.
EXT_PASS = ["등록 가능", "이미지 파일 확인", "이미지 직종 확인"]

# (열 이름, 키, 너비, 묶음).
# 키가 None이면 통화 후 사람이 채우는 칸이다. 프로그램은 절대 채우지 않는다(담당자 이름·전화번호 포함).
# 키가 "수식"이면 formulas()가 만드는 수식 칸, "그림"·"이미지파일"·"이미지종류"는 site_images가 채우는 칸이다.
# 그 밖의 키는 리드에서 읽는 공공데이터다.
# ①과 ②의 칸은 직직직 등록 창의 입력 칸과 이름·순서가 같다. 화면이 바뀌면 이 목록과 docs/JJJ_FORM.md를 함께 고친다.
FORMULA = "수식"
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
    # 지역 칸은 회사 주소와 근무 위치에서 뽑는다. 뽑지 못하면 '확인 필요'다.
    ("회사 지역", "지역계산", 9, AUTO),
    ("회사 시·군·구", "지역계산", 12, AUTO),
    ("현장 지역", "지역계산", 9, AUTO),
    ("현장 시·군·구", "지역계산", 14, AUTO),
    ("회사·현장", "지역계산", 20, AUTO),
    ("통화 상태", None, 11, CALL),
    ("통화일", None, 12, CALL),
    ("업체 확인", None, 11, CALL),
    ("게재 동의", None, 11, CALL),
    ("동의한 날", None, 12, CALL),
    ("동의 방법", None, 14, CALL),
    ("실제 고용 회사", None, 22, CALL),
    ("사업자등록번호", None, 14, CALL),
    ("등록할 계정", None, 12, CALL),
    ("번호 공개 동의", None, 11, CALL),
    ("사업자 상태", None, 12, CALL),
    ("체불·산재 명단", None, 14, CALL),
    ("프로젝트명", "현장명", 40, PROJECT),
    ("주소(도로명)", None, 30, PROJECT),
    ("상세주소", None, 16, PROJECT),
    ("시작일", "착공일", 12, PROJECT),
    ("종료일", "준공일", 12, PROJECT),
    ("프로젝트 설명", "프로젝트설명", 44, PROJECT),
    ("모집공고 제목", None, 24, POST),
    ("현장 이미지", "그림", 23, POST),
    ("이미지 파일", "이미지파일", 26, POST),
    ("이미지 종류", "이미지종류", 15, POST),
    ("모집 시작", None, 17, POST),
    ("모집 마감", None, 17, POST),
    ("근무 시작시간", None, 11, POST),
    ("근무 종료시간", None, 11, POST),
    ("근무위치 주소", FORMULA, 30, POST),
    ("근무위치 상세주소", None, 16, POST),
    ("세부 직종", None, 16, POST),
    ("모집 인원", None, 10, POST),
    ("일급(원)", None, 11, POST),
    ("채용 유형", None, 10, POST),
    ("타 팀 합류 허용", None, 11, POST),
    ("작업일", None, 24, POST),
    ("임금 지급일시", None, 11, POST),
    ("지급 기준일", None, 12, POST),
    ("픽업서비스", None, 11, POST),
    ("픽업 위치", None, 18, POST),
    ("식사", None, 9, POST),
    ("식사 제공 방식", None, 18, POST),
    ("주차", None, 9, POST),
    ("작업 내용·준비물", None, 30, POST),
    ("휴게시간(분)", None, 10, POST),
    ("추가 사항", FORMULA, 44, POST),
    ("담당자 이름", None, 12, POST),
    ("담당자 전화번호", None, 16, POST),
    ("등록 점검", FORMULA, 26, CHECK),
    (EXT_TEXT, FORMULA, 70, EXT),
    ("수요기관", "수요기관", 26, REF),
    ("계약구분", "계약구분", 10, REF),
    ("계약일", "날짜", 12, REF),
    ("출처", "출처", 11, REF),
    (C_BLANK, FORMULA, 14, CALC),
    (C_BIZ, FORMULA, 10, CALC),
    (C_START, FORMULA, 9, CALC),
    (C_END, FORMULA, 9, CALC),
    (C_SPAN, FORMULA, 9, CALC),
    (C_FIRST, FORMULA, 12, CALC),
    (C_LAST, FORMULA, 12, CALC),
    (C_HOURLY, FORMULA, 10, CALC),
    (C_FLOOR, FORMULA, 10, CALC),
    (C_BANNED, FORMULA, 12, CALC),
    (C_EXTRA, FORMULA, 30, CALC),
    (C_TEXT1, FORMULA, 30, CALC),
    (C_TEXT2, FORMULA, 30, CALC),
]
SHEET_NAMES = [name for name, _, _, _ in SHEET_COLS]
# 등록 창의 칸 이름과 순서(테스트가 엑셀과 견준다). 보조 칸 2개는 '추가 사항' 왼쪽에 있고 등록 창에는 없다.
PROJECT_FORM = ["프로젝트명", "주소(도로명)", "상세주소", "시작일", "종료일", "프로젝트 설명"]
POST_FORM = [
    "모집공고 제목", "현장 이미지", "이미지 파일", "이미지 종류", "모집 시작", "모집 마감",
    "근무 시작시간", "근무 종료시간", "근무위치 주소", "근무위치 상세주소", "세부 직종", "모집 인원",
    "일급(원)", "채용 유형", "타 팀 합류 허용", "작업일", "임금 지급일시", "지급 기준일",
    "픽업서비스", "픽업 위치", "식사", "식사 제공 방식", "주차", "추가 사항", "담당자 이름", "담당자 전화번호",
]
HELPER_COLS = ["작업 내용·준비물", "휴게시간(분)"]
HUMAN_DATE_COLS = {"통화일", "동의한 날", "지급 기준일"}
HUMAN_DATETIME_COLS = {"모집 시작", "모집 마감"}
# 글자 그대로 붙여 넣어야 하는 칸. 엑셀이 '07:00'을 시간으로, '010…'을 숫자로, 작업일을 날짜로 바꾸지 않게 한다.
HUMAN_TEXT_COLS = {"근무 시작시간", "근무 종료시간", "담당자 전화번호", "사업자등록번호", "작업일"}
HUMAN_DEFAULTS = {
    "통화 상태": CALL_STATES[0], "업체 확인": CHECK_STATES[0], "게재 동의": CONSENT_STATES[0],
    "등록할 계정": ACCOUNT_OK, "번호 공개 동의": "미확인", "사업자 상태": "미확인", "체불·산재 명단": "미확인",
}
FORM_COLS = [name for name, key, _, _ in SHEET_COLS if key is None]
# 직직직 화면에서 별표(필수)가 붙은 칸. 하나라도 비면 등록되지 않는다.
# 조건에 따라 필수가 되는 칸(팀일 때 타 팀 합류 허용, 주급·월급일 때 지급 기준일)은 점검 수식이 따로 본다.
REQUIRED_COLS = [
    "프로젝트명", "주소(도로명)", "시작일", "종료일",
    "모집공고 제목", "근무 시작시간", "근무 종료시간", "근무위치 주소",
    "세부 직종", "모집 인원", "일급(원)", "채용 유형", "작업일", "임금 지급일시",
    "담당자 이름", "담당자 전화번호",
]
_PROGRAM_KEYS = {"순위", "출처", "그림", "이미지파일", "이미지종류", "지역계산", FORMULA}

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
_FORMULA_FILL = PatternFill("solid", fgColor="E2EFDA")
_CALC_FILL = PatternFill("solid", fgColor="EDEDED")


def scope_name():
    """현장 목록에 남기는 지역을 말로."""
    return "전국" if config.REGION_ALL else "부울경(부산·울산·경남)"


def candidates(leads, today):
    """금액 범위 안의 리드를 그 안에서 다시 점수 매겨 돌려준다. 원본은 바꾸지 않는다."""
    in_range = [
        dict(x) for x in leads if config.CALL_MIN_WON <= x["규모"] <= config.CALL_MAX_WON
    ]
    return select.score(in_range, today=today)


# 엑셀 줄의 순서(2026-12-26 사용자 결정): 회사 주소(본사)의 시·도가 이 순서대로 앞에 온다. 여기 없는 곳은 그 뒤다.
REGION_ORDER = ["경남", "부산", "울산", "경북", "전남", "전북"]
REGION_OTHER = "기타"
REGION_FIRST_NAME = "회사 주소 기준 " + " → ".join(REGION_ORDER) + " → 그 밖의 지역"
UNKNOWN = "확인 필요"
GUESSED = "확인 필요(시·도는 추정)"
HOME = REGION_ORDER[0]
REGION_COLS = ["회사 지역", "회사 시·군·구", "현장 지역", "현장 시·군·구", "회사·현장"]
REL_BOTH = f"회사·현장 모두 {HOME}"
REL_OUT = f"{HOME} 회사 · 타지역 현장"
REL_IN = f"타지역 회사 · {HOME} 현장"
REL_NONE = "그 밖"
# 주소의 첫머리에 나오는 시·도 이름을 짧은 이름으로 바꾼다.
_SIDO = {
    "서울": ("서울특별시", "서울시", "서울"), "부산": ("부산광역시", "부산시", "부산"),
    "대구": ("대구광역시", "대구시", "대구"), "인천": ("인천광역시", "인천시", "인천"),
    "광주": ("광주광역시", "광주시", "광주"), "대전": ("대전광역시", "대전시", "대전"),
    "울산": ("울산광역시", "울산시", "울산"), "세종": ("세종특별자치시", "세종시", "세종"),
    "경기": ("경기도", "경기"), "강원": ("강원특별자치도", "강원도", "강원"),
    "충북": ("충청북도", "충북"), "충남": ("충청남도", "충남"),
    "전북": ("전북특별자치도", "전라북도", "전북"), "전남": ("전라남도", "전남"),
    "경북": ("경상북도", "경북"), "경남": ("경상남도", "경남"),
    "제주": ("제주특별자치도", "제주도", "제주"),
}
_SIDO_OF = {alias: short for short, aliases in _SIDO.items() for alias in aliases}


def split_region(address):
    """주소 글자에서 (시·도, 시·군·구)를 뽑는다. 뽑지 못한 쪽은 '확인 필요'다. 빈칸으로 두지 않는다.

    '경남(추정)'처럼 짐작한 값은 시·도만 쓰고 시·군·구에는 추정이라고 적는다.
    """
    text = str(address or "").replace(",", " ").replace("(추정)", " (추정) ")
    guessed = "(추정)" in text
    tokens = [t for t in text.split() if t != "(추정)"]
    for i, token in enumerate(tokens[:3]):
        sido = _SIDO_OF.get(token)
        if sido is None:
            continue
        if sido == "세종":
            return sido, "세종시"
        city = tokens[i + 1] if i + 1 < len(tokens) else ""
        if len(city) >= 2 and city[-1] in "시군구":
            return sido, city
        return sido, GUESSED if guessed else UNKNOWN
    return UNKNOWN, UNKNOWN


def region_cols(company_address, site_place):
    """지역 칸 5개의 값. 회사는 본사 주소, 현장은 근무 위치에서 뽑는다."""
    c_sido, c_city = split_region(company_address)
    s_sido, s_city = split_region(site_place)
    if UNKNOWN in (c_sido, s_sido):
        relation = UNKNOWN
    elif c_sido == HOME and s_sido == HOME:
        relation = REL_BOTH
    elif c_sido == HOME:
        relation = REL_OUT
    elif s_sido == HOME:
        relation = REL_IN
    else:
        relation = REL_NONE
    return dict(zip(REGION_COLS, [c_sido, c_city, s_sido, s_city, relation]))


def region_group(sido):
    """지역을 고르는 선택 칸의 이름: 순서에 있는 시·도는 그대로, 나머지는 '기타'."""
    return sido if sido in REGION_ORDER else REGION_OTHER


def lookup_first(leads):
    """회사 주소를 물을 순서. 발주·수요기관이 REGION_ORDER의 지역인 계약을 그 순서대로 앞에 둔다.

    그 지역의 공사는 그 지역 회사가 맡는 일이 많아서, 조회 건수에 한도가 있어도 경남 회사를 덜 놓친다.
    같은 순위 안에서는 받은 순서(점수순)를 지킨다. 기관 지역은 묻는 순서에만 쓰고 엑셀의 지역 칸에는 쓰지 않는다.
    """
    def rank(lead):
        sido = lead.get("지역") or ""
        return REGION_ORDER.index(sido) if sido in REGION_ORDER else len(REGION_ORDER)

    return sorted(leads, key=rank)


def region_first(leads):
    """회사 주소의 시·도 순서(REGION_ORDER)로 줄을 세우고, 같은 지역 안에서는 시·군·구끼리 묶는다.

    같은 시·군·구 안에서는 원래 순서(점수순)를 지킨다. 시·군·구 묶음끼리는 가장 앞에 있던 줄의 순서를 따른다.
    회사 지역을 뽑지 못한 줄은 맨 뒤로 간다.
    """
    keyed, first_seen = [], {}
    for i, lead in enumerate(leads):
        values = shown(lead)
        sido, city = values["회사 지역"], values["회사 시·군·구"]
        if sido == UNKNOWN:
            rank = len(REGION_ORDER) + 1
        elif sido in REGION_ORDER:
            rank = REGION_ORDER.index(sido)
        else:
            rank = len(REGION_ORDER)
        group = (rank, sido, city)
        first_seen.setdefault(group, i)
        keyed.append(((rank, first_seen.setdefault((rank, sido), i), city == UNKNOWN, first_seen[group], i), lead))
    return [lead for _, lead in sorted(keyed, key=lambda pair: pair[0])]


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


def _minutes(cell):
    """'07:00' 같은 글자(또는 엑셀 시간 값)를 분으로 바꾸는 수식."""
    return (
        f'=IF({cell}="","",IF(ISNUMBER({cell}),ROUND({cell}*1440,0),'
        f'IFERROR(VALUE(LEFT({cell},FIND(":",{cell})-1))*60+VALUE(MID({cell},FIND(":",{cell})+1,2)),"")))'
    )


def _day(cell, text):
    """'2027-01-11~2027-01-15' 같은 작업일 글자에서 날짜 하나(text가 가리키는 10글자)를 읽는 수식."""
    return (
        f'=IF({cell}="","",IF(ISNUMBER({cell}),{cell},'
        f'IFERROR(IF(AND(MID({text},5,1)="-",MID({text},8,1)="-"),'
        f'DATE(VALUE(MID({text},1,4)),VALUE(MID({text},6,2)),VALUE(MID({text},9,2))),""),"")))'
    )


def _hourly(year):
    """연도 식에 맞는 최저임금 시급을 고르는 수식 조각. 표에 없는 연도는 오류가 된다."""
    out = "NA()"
    for known in sorted(config.MIN_HOURLY_BY_YEAR, reverse=True):
        out = f"IF({year}={known},{config.MIN_HOURLY_BY_YEAR[known]},{out})"
    return out


def formulas(row):
    """그 줄의 수식 칸을 {칸 이름: 수식}으로 돌려준다.

    수식 하나가 너무 길어지지 않게(IF 64단계, 8,192자 제한) 계산용 칸으로 나눴다.
    """
    def r(name):
        return f"{_col(name)}{row}"

    trade, kind, file = r("세부 직종"), r("이미지 종류"), r("이미지 파일")
    hire, pay_when, pay = r("채용 유형"), r("임금 지급일시"), r("일급(원)")
    employer, bizno, rest, days = r("실제 고용 회사"), r("사업자등록번호"), r("휴게시간(분)"), r("작업일")
    sm, em, span = r(C_START), r(C_END), r(C_SPAN)
    first, last, hourly, floor = r(C_FIRST), r(C_LAST), r(C_HOURLY), r(C_FLOOR)
    blank, biz_ok, banned, extra = r(C_BLANK), r(C_BIZ), r(C_BANNED), r(C_EXTRA)
    trades = f"'{TRADE_SHEET}'!$A$2:$A${len(JJJ_TRADES) + 1}"
    sep = '" / "'

    first_blank = '""'
    for name in reversed(REQUIRED_COLS):
        first_blank = f'IF({r(name)}="","{name}",{first_blank})'

    digits = f'SUBSTITUTE(TRIM({bizno}&""),"-","")'
    weights = (1, 3, 7, 1, 3, 7, 1, 3, 5)
    total = "+".join(f"VALUE(MID({digits},{i},1))*{w}" for i, w in enumerate(weights, 1))
    total += f"+INT(VALUE(MID({digits},9,1))*5/10)"

    words = f'{r("모집공고 제목")}&" "&{r("작업 내용·준비물")}'
    found = '""'
    for word in reversed(config.BANNED_WORDS):
        found = f'IF(ISNUMBER(SEARCH("{word}",{words})),"{word}",{found})'

    rest_bad = (
        f"IF(NOT(ISNUMBER({rest})),TRUE,OR({rest}<0,{rest}>={span},"
        f"AND({span}-{rest}>=480,{rest}<60),AND({span}-{rest}>=240,{rest}<30)))"
    )
    file_trade = f'IFERROR(MID({file},FIND("_",{file})+1,LEN({file})-FIND("_",{file})-4),"")'
    checks = [
        (f'{r("업체 확인")}<>"확인됨"', '"업체 확인 전"'),
        (f'OR({r("게재 동의")}<>"동의함",{r("동의한 날")}="",{r("동의 방법")}="")', '"게재 동의 필요"'),
        (f'OR({employer}="",{biz_ok}<>"맞음")', '"고용 회사 확인"'),
        (f'{r("등록할 계정")}<>"{ACCOUNT_OK}"', '"등록할 계정 확인"'),
        (f'{blank}<>""', f'"빈칸: "&{blank}'),
        (f'AND({hire}="팀",{r("타 팀 합류 허용")}="")', '"빈칸: 타 팀 합류 허용"'),
        (f'AND({pay_when}<>"일급",{r("지급 기준일")}="")', '"지급 기준일 필요"'),
        (f"SUMPRODUCT(--({trades}={trade}))=0", '"직종은 목록에서 고르기"'),
        (f'AND({trade}="{GENERAL_LABOR}",OR({hire}="팀",{pay_when}="일급"))', '"보통인부는 개인, 주급·월급만 가능"'),
        (f'OR({r("종료일")}<TODAY(),{r("종료일")}<{r("시작일")})', '"프로젝트 날짜 확인"'),
        (f'{span}=""', '"근무시간 확인"'),
        (rest_bad, '"휴게시간 확인"'),
        (f'{hourly}=""', '"작업일 확인"'),
        (f"OR({sm}<360,{em}>1320)", '"야간 근무는 따로 확인"'),
        (f"IF(ISNUMBER({pay}),{pay}<{floor},TRUE)", f'"최저임금 미달: "&TEXT({floor},"#,##0")&"원부터"'),
        (f'{r("번호 공개 동의")}<>"동의함"', '"번호 공개 동의 필요"'),
        (f'{r("사업자 상태")}<>"{BIZ_OK}"', '"사업자 상태 확인"'),
        (f'{r("체불·산재 명단")}<>"{LIST_OK}"', '"체불·산재 명단 확인"'),
        (f'{banned}<>""', f'"쓰지 않는 말: "&{banned}'),
        (f'AND({kind}<>"",{kind}<>"{site_images.NONE}",{file}="")', '"이미지 파일 확인"'),
        (f'AND({kind}="{site_images.AI}",{file_trade}<>{trade})', '"이미지 직종 확인"'),
    ]
    check = "=" + "".join(f"IF({cond},{text}," for cond, text in checks) + f'"{READY}"' + ")" * len(checks)

    # 외부 공고 원문: 통화에서 들은 세부 내용을 빠짐없이 한 줄로 잇는다. 빈칸은 건너뛴다.
    def piece(label, name):
        return f'IF({r(name)}="","",{sep}&"{label}: "&{r(name)})'

    def shown_as(name, fmt):
        return f'IF(ISNUMBER({r(name)}),TEXT({r(name)},"{fmt}"),{r(name)})'

    def with_note(label, name, note):
        return (
            f'IF({r(name)}="","",{sep}&"{label}: "&{r(name)}'
            f'&IF({r(note)}="",""," ("&{r(note)}&")"))'
        )

    day, clock, stamp = "yyyy-mm-dd", "hh:mm", "yyyy-mm-dd hh:mm"
    text1 = (
        f'="회사: "&{employer}&IF({bizno}="",""," (사업자등록번호 "&{bizno}&")")'
        f'&{piece("현장", "프로젝트명")}&{piece("공고 제목", "모집공고 제목")}&{piece("직종", "세부 직종")}'
        f'&IF({r("모집 인원")}="","",{sep}&"모집 인원: "&{r("모집 인원")}&"명")'
        f'&IF({r("근무위치 주소")}="","",{sep}&"근무지: "&{r("근무위치 주소")}'
        f'&IF({r("근무위치 상세주소")}="",""," "&{r("근무위치 상세주소")}))'
        f'&{piece("작업일", "작업일")}'
        f'&IF({r("근무 시작시간")}="","",{sep}&"근무시간: "&{shown_as("근무 시작시간", clock)}'
        f'&"~"&{shown_as("근무 종료시간", clock)}&IF({rest}="","",", 휴게 "&{rest}&"분"))'
        f'&IF({pay}="","",{sep}&"임금: 일급 "&{shown_as("일급(원)", "#,##0")}&"원")'
        f'&IF({pay_when}="","",{sep}&"임금 지급: "&{pay_when}'
        f'&IF({r("지급 기준일")}="","",", 지급 기준일 "&{shown_as("지급 기준일", day)}))'
    )
    text2 = (
        f'=IF({hire}="","",{sep}&"채용 유형: "&{hire}'
        f'&IF({r("타 팀 합류 허용")}="","",", 타 팀 합류 "&{r("타 팀 합류 허용")}))'
        f'&IF({r("모집 시작")}="","",{sep}&"모집 시작: "&{shown_as("모집 시작", stamp)})'
        f'&IF({r("모집 마감")}="","",{sep}&"모집 마감: "&{shown_as("모집 마감", stamp)})'
        f'&{with_note("픽업", "픽업서비스", "픽업 위치")}&{with_note("식사", "식사", "식사 제공 방식")}'
        f'&{piece("주차", "주차")}&{piece("작업 내용", "작업 내용·준비물")}&{piece("공사", "프로젝트 설명")}'
        f'&IF({r("시작일")}="","",{sep}&"공사 기간: "&{shown_as("시작일", day)}&"~"&{shown_as("종료일", day)})'
        f'&IF({r("담당자 이름")}="","",{sep}&"문의: "&{r("담당자 이름")}&" "&{r("담당자 전화번호")})'
    )
    state = r("등록 점검")
    passed = ",".join(f'{state}="{text}"' for text in EXT_PASS)

    return {
        "근무위치 주소": f'=IF({r("주소(도로명)")}="","",{r("주소(도로명)")})',
        "추가 사항": f'=IF({extra}="","",MID({extra},4,2000))',
        "등록 점검": check,
        EXT_TEXT: f'=IF(OR({passed}),{r(C_TEXT1)}&{r(C_TEXT2)},"")',
        C_TEXT1: text1,
        C_TEXT2: text2,
        C_BLANK: "=" + first_blank,
        C_BIZ: (
            f'=IF({digits}="","",IFERROR(IF(AND(LEN({digits})=10,'
            f'MOD(10-MOD({total},10),10)=VALUE(MID({digits},10,1))),"맞음","틀림"),"틀림"))'
        ),
        C_START: _minutes(r("근무 시작시간")),
        C_END: _minutes(r("근무 종료시간")),
        C_SPAN: (
            f'=IF(OR({sm}="",{em}=""),"",IF(OR({em}<={sm},{em}>=1440,MOD({sm},30)<>0,MOD({em},30)<>0),"",{em}-{sm}))'
        ),
        C_FIRST: _day(days, f"TRIM({days})"),
        C_LAST: _day(days, f"RIGHT(TRIM({days}),10)"),
        C_HOURLY: (
            f'=IF(OR({first}="",{last}=""),"",IF(OR({first}<TODAY(),{last}<{first}),"",'
            f'IFERROR(MAX({_hourly(f"YEAR({first})")},{_hourly(f"YEAR({last})")}),"")))'
        ),
        C_FLOOR: (
            f'=IF(OR({hourly}="",{span}="",NOT(ISNUMBER({rest}))),"",'
            f"ROUNDUP({hourly}*(MIN({span}-{rest},480)+1.5*MAX({span}-{rest}-480,0))/60,0))"
        ),
        C_BANNED: "=" + found,
        C_EXTRA: (
            f'=IF({employer}="","",{sep}&"구인 업체: "&{employer}'
            f'&IF({bizno}="",""," (사업자등록번호 "&{bizno}&")"))'
            f'&IF({r("작업 내용·준비물")}="","",{sep}&"작업 내용: "&{r("작업 내용·준비물")})'
            f'&IF({rest}="","",{sep}&"휴게 "&{rest}&"분")'
            f'&IF({kind}="{site_images.AI}",{sep}&"{AI_NOTE}","")'
        ),
    }


def check_formula(row):
    """'등록 점검' 칸의 수식. 위에서부터 처음 걸린 이유를 보여 주고, 다 통과하면 '등록 가능'이 된다."""
    return formulas(row)["등록 점검"]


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
    if key == "홈페이지":
        return no_email(lead.get(key, ""))
    return lead.get(key, "")


def no_email(value):
    """홈페이지 칸에 이메일 주소가 들어온 것은 버린다(개인정보일 수 있다)."""
    return "" if "@" in str(value or "") else value


def shown(lead):
    """한 줄에 프로그램이 채우는 값을 {칸 이름: 값}으로. '출처'는 링크 주소다.

    리드에 "_표시"가 있으면(이미 만든 엑셀에서 옮겨 온 줄) 그 값을 그대로 쓴다.
    """
    if "_표시" in lead:
        out = dict(lead["_표시"])
    else:
        out = {}
        for name, key, _, _ in SHEET_COLS:
            if key is None or key in _PROGRAM_KEYS:
                continue
            out[name] = _to_date(lead.get(key, "")) if key in DATE_KEYS else _value(lead, key)
        out["출처"] = lead.get("출처") or ""
    out.update(region_cols(out.get("회사 주소"), out.get("근무 위치")))
    return out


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


def _dropdown(ws, name, formula, last, prompt=None):
    letter = _col(name)
    rule = DataValidation(type="list", formula1=formula)
    if prompt:
        rule.showInputMessage = True
        rule.promptTitle = name
        rule.prompt = prompt
    ws.add_data_validation(rule)
    rule.add(f"{letter}3:{letter}{last}")


def _add_picture(ws, row, col, thumb):
    """축소본 그림을 그 칸에 넣는다. 줄을 따라 움직이게 칸에 고정한다."""
    img = SheetImage(str(thumb))
    width, height = config.SITE_IMAGE_SHOWN
    marker = AnchorMarker(col=col - 1, colOff=pixels_to_EMU(5), row=row - 1, rowOff=pixels_to_EMU(3))
    img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(pixels_to_EMU(width), pixels_to_EMU(height)))
    img.width, img.height = width, height
    ws.add_image(img)
    ws.row_dimensions[row].height = config.SITE_IMAGE_ROW_PT


def _main_sheet(ws, chosen, pictures):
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
        values = shown(lead)
        made = formulas(r)
        picture = pictures.get(r - 2)
        for col, (name, key, _, group) in enumerate(SHEET_COLS, 1):
            if key == "순위":
                _put(ws, r, col, r - 2)
            elif key == FORMULA:
                # 이 프로그램이 만든 수식이라 _put을 거치지 않고 수식으로 넣는다.
                cell = ws.cell(row=r, column=col)
                cell.value = made[name]
                cell.alignment = _WRAP
                cell.fill = _CALC_FILL if group == CALC else _FORMULA_FILL
                if name in (C_FIRST, C_LAST):
                    cell.number_format = "yyyy-mm-dd"
            elif key == "출처":
                if values.get("출처"):
                    link = _put(ws, r, col, "계약 보기")
                    link.hyperlink = values["출처"]
                    link.font = _LINK
            elif key == "그림":
                if picture:
                    _add_picture(ws, r, col, picture.thumb)
            elif key == "이미지파일":
                if picture:
                    _put(ws, r, col, picture.name)
            elif key == "이미지종류":
                _put(ws, r, col, picture.kind if picture else site_images.NONE)
            elif key:
                value = values.get(name, "")
                if key in DATE_KEYS:
                    _put(ws, r, col, "" if value is None else value).number_format = "yyyy-mm-dd"
                elif value not in ("", None):
                    cell = _put(ws, r, col, value)
                    if key == "규모":
                        cell.number_format = "#,##0.0"
            else:
                cell = ws.cell(row=r, column=col)
                cell.fill = _HUMAN_FILL
                cell.alignment = _WRAP
                if name in HUMAN_DATE_COLS:
                    cell.number_format = "yyyy-mm-dd"
                elif name in HUMAN_DATETIME_COLS:
                    cell.number_format = "yyyy-mm-dd hh:mm"
                elif name in HUMAN_TEXT_COLS:
                    cell.number_format = "@"
                elif name in HUMAN_DEFAULTS:
                    cell.value = HUMAN_DEFAULTS[name]
    if chosen:
        last = len(chosen) + 2
        for name, choices in DROPDOWNS.items():
            _dropdown(ws, name, '"' + ",".join(choices) + '"', last)
        # 세부 직종은 선택지가 많아 '직종목록' 시트를 가리킨다.
        _dropdown(
            ws, "세부 직종", f"='{TRADE_SHEET}'!$A$2:$A${len(JJJ_TRADES) + 1}", last,
            prompt=GENERAL_LABOR_NOTE + ". 보통인부 공고는 기능공 앱 목록에 나오지 않습니다.",
        )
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


def _copy_sheet(src, dst):
    """이미 만든 엑셀의 시트(전체(참고))를 값·날짜 형식·링크 그대로 옮긴다."""
    for row in src.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            if cell.row == 1:
                _head(dst, 1, cell.column, cell.value)
                continue
            value = cell.value.date() if isinstance(cell.value, datetime) else cell.value
            new = _put(dst, cell.row, cell.column, value)
            new.number_format = cell.number_format
            if cell.hyperlink is not None and cell.hyperlink.target:
                new.hyperlink = cell.hyperlink.target
                new.font = _LINK
    for letter, dim in src.column_dimensions.items():
        if dim.width:
            dst.column_dimensions[letter].width = dim.width
    dst.freeze_panes = src.freeze_panes
    if src.auto_filter.ref:
        dst.auto_filter.ref = src.auto_filter.ref
    _print_setup(dst, "1:1")


def _trade_sheet(ws):
    _head(ws, 1, 1, "직직직 세부 직종")
    ws.column_dimensions["A"].width = 24
    for r, name in enumerate(JJJ_TRADES, 2):
        _put(ws, r, 1, name)


def _gallery_sheet(ws, gallery, pictures):
    """만든 예상 이미지를 모두 보여 준다. 통화 뒤에 직종이 추정과 다르면 여기서 맞는 파일을 고른다."""
    used = {}
    for picture in pictures.values():
        used[picture.name] = used.get(picture.name, 0) + 1
    heads = [("그림", 23), ("이미지 파일", 30), ("공사 종류", 22), ("직종", 20), ("쓰인 줄 수", 10)]
    for col, (name, width) in enumerate(heads, 1):
        _head(ws, 1, col, name)
        ws.column_dimensions[get_column_letter(col)].width = width
    for r, picture in enumerate(gallery, 2):
        _add_picture(ws, r, 1, picture.thumb)
        _put(ws, r, 2, picture.name)
        _put(ws, r, 3, picture.site)
        _put(ws, r, 4, picture.trade)
        _put(ws, r, 5, used.get(picture.name, 0))
    ws.freeze_panes = "A2"
    _print_setup(ws, "1:1")


def _pictures(chosen, tmp, image_dir, photo_dir):
    """줄마다 쓸 그림을 고른다. 그림을 못 만들어도 엑셀은 만들어져야 하므로 오류는 알리기만 한다."""
    items = []
    for rank, lead in enumerate(chosen, 1):
        values = shown(lead)
        items.append((rank, values.get("공종·업종"), values.get("직종(추정)")))
    try:
        return site_images.prepare(items, tmp, image_dir, photo_dir)
    except Exception as exc:  # noqa: BLE001 - 어떤 오류든 엑셀은 그림 없이 만든다
        print(f"현장 이미지를 넣지 못했다: {exc}")
        return {}, []


def write_xlsx(path, chosen, everything, images=True, image_dir=None, photo_dir=None, full_from=None):
    """엑셀을 쓴다. 돌려주는 것: ({순위: Picture}, [예상 이미지 Picture]).

    full_from에 시트를 주면 '전체(참고)'를 everything으로 다시 만들지 않고 그 시트를 옮긴다.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_TITLE
    with tempfile.TemporaryDirectory() as tmp:
        pictures, gallery = _pictures(chosen, tmp, image_dir, photo_dir) if images else ({}, [])
        _main_sheet(ws, chosen, pictures)
        full = wb.create_sheet(FULL_SHEET)
        if full_from is not None:
            _copy_sheet(full_from, full)
        else:
            _fill_sheet(full, everything)
        notes_ws = wb.create_sheet(NOTES_SHEET)
        notes_ws.column_dimensions["A"].width = 120
        from . import callsheet  # callsheet가 이 모듈을 쓰므로 여기서 불러온다
        for r, line in enumerate(notes() + callsheet.notes(), 1):
            _put(notes_ws, r, 1, line)
        _trade_sheet(wb.create_sheet(TRADE_SHEET))
        _gallery_sheet(wb.create_sheet(GALLERY_SHEET), gallery, pictures)
        callsheet.add_sheets(wb, chosen)
        wb.save(path)  # 축소본 파일은 저장할 때 읽으므로 임시 폴더 안에서 저장한다
    return pictures, gallery


def notes():
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    wages = ", ".join(f"{year}년 시급 {won:,}원" for year, won in sorted(config.MIN_HOURLY_BY_YEAR.items()))
    return [
        f"'{SHEET_TITLE}' 시트 보는 법",
        "",
        "한 줄이 현장 하나다. 주황색 칸은 통화 후 사람이 채우고, 연두색 칸은 다른 칸의 값으로 만드는 수식이다(고쳐 써도 된다). 나머지는 공공데이터로 채운 값이다.",
        "①과 ②의 칸은 직직직 기업 웹(company.3jik.com)의 '새 프로젝트 등록', '새 모집공고 등록' 창과 이름·순서가 같다. 등록 창을 위에서 아래로 보면서 엑셀을 왼쪽에서 오른쪽으로 복사해 붙인다.",
        f"'등록 점검' 칸이 '{READY}'인 줄만 직직직에 올린다. 다른 글이 보이면 그 글이 막힌 이유다. 위에서부터 처음 걸린 이유 하나만 보인다.",
        "주황색 칸이 많이 비어 있는 것은 오류가 아니다. 인원, 일급, 작업일, 근무시간, 주소는 공공데이터에 없어서 프로그램이 채우지 않는다.",
        f"남긴 현장: {scope_name()}, {low:g}억~{high:g}억 원, 아직 준공하지 않았고 일용 인력이 드는 공사.",
        f"줄의 순서: {REGION_FIRST_NAME}. 같은 지역 안에서는 회사의 시·군·구끼리 묶고, 그 안에서는 점수가 높은 현장이 위에 온다. 통화용(출력)과 공고 올리기 시트도 같은 순서다.",
        f"{HOME} 업체를 최대한 채우는 법(2026-12-26 사용자 결정): 점수 상위 {config.SHEET_MAX}곳만 보지 않고, 공고를 올릴 수 있는 현장 가운데 최대 {config.CORP_LOOKUP_MAX}곳의 회사 주소를 확인한 뒤 위의 지역 순서로 세워 앞에서부터 {config.SHEET_MAX}줄을 싣는다. 그래서 {HOME} 회사는 점수가 낮아도 실리고, 뒤 순서 지역의 회사는 점수가 높아도 빠질 수 있다. 빠진 계약은 '{FULL_SHEET}' 시트에 있다.",
        f"지역 칸: '회사 지역'·'회사 시·군·구'는 회사 주소(본사)에서, '현장 지역'·'현장 시·군·구'는 근무 위치에서 뽑는다. 뽑지 못하면 '{UNKNOWN}'이라고 적는다. 근무 위치가 짐작한 값이면 현장 시·군·구에 '{GUESSED}'이라고 적는다.",
        f"'회사·현장' 칸: '{REL_BOTH}', '{REL_OUT}'(회사는 {HOME}인데 현장은 다른 지역), '{REL_IN}'(회사는 다른 지역인데 현장이 {HOME}), '{REL_NONE}', '{UNKNOWN}'. 기능공이 일하러 가는 곳은 현장이므로 공고의 근무 위치에는 통화에서 들은 현장 주소를 쓴다. 회사 주소를 쓰지 않는다.",
        "지역별로 걸러 보기: 머리글의 필터 단추(▼)에서 '회사 지역'이나 '현장 지역'을 고른다. 통화용(출력) 시트는 위쪽의 '지역 고르기' 칸에서 지역을 고른 뒤 데이터 > 다시 적용(Ctrl+Alt+L)을 누르면 그 지역만 보이고, 그대로 인쇄하면 그 지역만 인쇄된다.",
        "이 엑셀은 매주 월요일 아침에 새로 만들어진다. 지난주 엑셀에 적은 통화 기록은 새 엑셀로 넘어오지 않으므로 지난주 파일을 따로 보관한다.",
        "뺀 계약: 준공일이 지난 것, 이름에 " + "·".join(config.NO_LABOR_WORDS) + "이 들어간 것. 빠진 계약은 '전체(참고)' 시트에 있다.",
        "맨 오른쪽 회색 '계산용' 칸은 점검 수식이 쓰는 칸이다. 고치지 않는다.",
        "",
        "통화 기록 (올려도 되는지 판단하는 칸. 등록 창에는 없다)",
        "업체 확인: 업체가 통화에서 직접 말한 내용으로 채웠으면 '확인됨'으로 바꾼다. 등록한 뒤에는 '등록함'으로 바꾼다.",
        "게재 동의, 동의한 날, 동의 방법: 이 내용으로 공고를 올려도 된다는 업체의 동의를 받은 날과 방법(문자, 이메일, 서면, 전화(메모 남김))을 남긴다.",
        "실제 고용 회사, 사업자등록번호: 근로계약을 맺고 임금을 주는 회사와 그 사업자등록번호 10자리. 원청이 아니라 하도급 회사일 수 있다. 번호의 검증 숫자가 맞지 않으면 점검이 막는다.",
        f"등록할 계정: 공고는 직직직 '{ACCOUNT_OK}'에서 올린다(2026-12-26 사용자 결정. 기업이 직접 올리지 않는다). 처음부터 '{ACCOUNT_OK}'로 채워져 있고, 다른 값이면 점검이 막는다.",
        "번호 공개 동의: 담당자가 이름·전화번호를 공고에 실어도 된다고 했는지.",
        "사업자 상태: 국세청 홈택스의 사업자등록 상태 조회에서 본 결과. 체불·산재 명단: 고용노동부의 체불사업주 명단과 산재 관련 공표 명단에 그 회사가 없는지 본 결과.",
        "",
        "① 새 프로젝트 등록 (프로젝트 관리 > 새 프로젝트)",
        "필수 칸: 프로젝트명, 주소, 시작일, 종료일. 상세주소와 프로젝트 설명은 선택이다. 프로젝트 등록 창에는 사진 칸이 없다.",
        "프로젝트명, 시작일, 종료일, 프로젝트 설명은 계약 정보로 미리 채웠다. 시작일은 착공일, 종료일은 준공일이다. 종료일은 시작일보다 빠를 수 없다.",
        "주소는 직직직 화면에서 '주소 검색' 버튼으로만 넣는다(직접 칠 수 없다). 공공데이터에는 시·군·구까지만 있어서 통화에서 현장 주소를 물어 적는다.",
        "",
        "② 새 모집공고 등록 (프로젝트를 연 뒤 > 새 모집공고)",
        "필수 칸: 모집공고 제목, 근무시간, 근무위치, 세부 직종, 모집 인원, 일급, 채용 유형, 작업일, 임금 지급일시, 담당자 이름·전화번호. 채용 유형이 '팀'이면 타 팀 합류 허용도, 주급·월급이면 지급 기준일도 필수다.",
        "모집공고 제목에는 통화에서 들은 작업 이름을 직접 적는다(예: 거푸집 조립). 앱에는 '프로젝트명 - 모집공고 제목 - 세부 직종'으로 이어져 나오므로 제목에 현장 이름이나 직종 이름을 다시 적지 않는다.",
        "현장 이미지: 등록 창의 제목 바로 아래에 1장 올린다(jpg·png, 10MB 이하). 엑셀의 그림은 축소본이다. 등록 창에는 images_날짜.zip 안의 같은 이름 파일(1200×800)을 올린다.",
        "엑셀에서 줄을 정렬하면 그림이 줄과 어긋날 수 있다. 그림이 아니라 '이미지 파일' 칸의 이름을 기준으로 삼는다.",
        f"이미지 종류: 업체가 준 실제 사진이면 '{site_images.PHOTO}', 프로그램이 넣은 그림이면 '{site_images.AI}', 올리지 않으면 '{site_images.NONE}'. 예상 이미지는 공사 종류와 직종(추정)의 첫 번째 직종에 맞춰 그린 그림이고 아래쪽 띠에 실제 현장이 아니라고 적혀 있다.",
        f"통화 뒤에 직종이 추정과 다르면 '{GALLERY_SHEET}' 시트에서 맞는 파일을 골라 '이미지 파일' 칸에 그 이름을 적는다. 맞는 그림이 없으면 이미지 종류를 '{site_images.NONE}'으로 바꾼다. 업체 사진을 받으면 site_photos/순위.jpg로 넣고 엑셀을 다시 만들거나, 이미지 종류와 파일 이름을 직접 고친다.",
        "업체 홈페이지, 뉴스, 지도, 다른 구인 사이트의 사진은 가져오지 않는다. 업체 사진이 든 엑셀과 zip은 GitHub에 올리지 않는다.",
        "모집 시작·마감은 날짜와 시각을 함께 적는다(2027-01-04 09:00). 날짜만 고르면 시작은 00:00, 마감은 23:59가 된다. 비우면 즉시 시작, 상시 모집이다.",
        "근무 시작·종료시간은 07:00처럼 30분 단위로 적는다. 종료는 시작보다 늦어야 하고 자정(00:00)은 안 된다. 담당자 전화번호는 숫자만 적는다.",
        "근무위치 주소는 프로젝트 주소와 같게 채워진다. 집합 장소가 다르면 그 칸에 직접 적는다.",
        f"세부 직종은 '{TRADE_SHEET}' 시트의 이름 중에서 고른다. 직직직 화면의 선택지와 같다.",
        f"{GENERAL_LABOR_NOTE}. 그래서 보통인부 공고는 기능공 앱 목록에 나오지 않는다. 보통인부는 팀 채용과 '일급' 지급을 고를 수 없다(개인, 주급·월급만).",
        "직종이 여러 개면(화면의 '직종 추가') 그 현장 줄을 복사해 직종마다 한 줄씩 적는다. 세부 직종, 모집 인원, 일급, 채용 유형, 타 팀 합류 허용, 작업일만 직종마다 다르고 나머지는 공고 하나에 한 벌이다. 같은 공고에 같은 직종을 두 번 넣을 수 없고, 이미지는 첫 줄의 것을 쓴다.",
        "작업일은 화면의 달력에서 고르는 날짜다. 지난 날은 고를 수 없다. 2027-01-11~2027-01-15처럼 적고, 띄엄띄엄이면 2027-01-11, 2027-01-13처럼 쉼표로 잇는다.",
        "임금 지급일시가 주급·월급이면 지급 기준일에 날짜 하나를 적는다. 주급은 그 날짜의 요일이 매주 지급 요일, 월급은 그 날짜의 일자가 매월 지급일이 된다. 일급은 매일 지급이라 비워 둔다.",
        "픽업서비스가 '제공'이면 픽업 위치를, 식사가 '제공'이면 식사 제공 방식(예: 중식 도시락 제공)을 적는다.",
        "'작업 내용·준비물'과 '휴게시간(분)'은 등록 창에 없는 보조 칸이다. 추가 사항은 이 두 칸과 구인 업체 이름·사업자등록번호를 ' / '로 이어 만든다. 줄바꿈이 없어서 그대로 복사해 붙이면 된다.",
        "화면이 미리 넣어 주는 값(일급 82,560원(2026년 최저임금), 담당자 = 로그인한 계정의 이름·번호)은 그대로 두면 안 된다. 업체가 말한 값으로 바꾼다.",
        "",
        "④ 관리자 웹 외부 공고에 붙일 글 (지금은 모든 공고를 이 길로 올린다. 2026-12-26 사용자 결정)",
        f"관리자 웹(admin.3jik.com)의 모집공고 › 외부 공고 › '+ 공고 등록'에 '{EXT_TEXT}' 칸을 그대로 복사해 붙인다. 화면이 원문에서 회사명, 직종, 주소, 작업 기간, 모집 인원, 모집 마감, 급여, 연락을 뽑아 초안을 만든다. 초안의 값이 엑셀과 같은지 사람이 확인하고 승인한다.",
        f"'{EXT_TEXT}'은 통화 기록과 ①·②에 적은 세부 내용(회사, 현장, 제목, 직종, 인원, 근무지, 작업일, 근무시간·휴게, 임금·지급, 채용 유형, 모집 기간, 픽업·식사·주차, 작업 내용, 공사 정보·기간, 문의)을 ' / '로 이은 한 줄이다. 빈칸은 건너뛴다.",
        f"'등록 점검'이 '{READY}'인 줄에만 원문이 생긴다. 외부 공고에는 현장 이미지를 올리지 않으므로 이미지 점검(이미지 파일 확인, 이미지 직종 확인)에만 걸린 줄도 원문이 생긴다. 그 밖의 이유로 막힌 줄은 비어 있다.",
        "회사명에는 '직직직'이 아니라 원문 맨 앞의 '회사: ○○'(실제 고용 회사)가 들어가야 한다. 초안의 회사명이 다르면 고친다.",
        "",
        "등록 점검이 보는 순서",
        "업체 확인 → 게재 동의(날·방법) → 고용 회사·사업자등록번호 → 등록할 계정 → 필수 칸 → 타 팀 합류 허용 → 지급 기준일 → 직종 목록 → 보통인부 규칙 → 프로젝트 날짜 → 근무시간 → 휴게시간 → 작업일 → 야간 근무 → 최저임금 → 번호 공개 동의 → 사업자 상태 → 체불·산재 명단 → 쓰지 않는 말 → 이미지 파일 → 이미지 직종.",
        f"최저임금: {wages}. 프로젝트 기간이 아니라 작업일의 연도로 본다. 작업일이 두 해에 걸치면 높은 쪽을 쓴다. 휴게시간을 뺀 근무시간으로 계산하고 8시간을 넘는 시간은 1.5배로 친다.",
        "작업일 확인: 작업일의 첫 날짜와 마지막 날짜를 2027-01-11 꼴로 읽지 못했거나, 지난 날짜이거나, 그 해의 최저임금이 아직 프로그램에 없을 때 뜬다.",
        "야간 근무는 따로 확인: 06시 전이나 22시 뒤가 끼면 야간 가산이 붙어 이 점검으로는 계산하지 못한다. 사람이 따로 계산한다.",
        "휴게시간 확인: 휴게시간이 비었거나, 휴게를 뺀 근무가 8시간 이상인데 60분 미만, 4시간 이상인데 30분 미만일 때 뜬다.",
        "쓰지 않는 말: 모집공고 제목과 작업 내용·준비물에 " + ", ".join(dict.fromkeys(w.replace(" ", "") for w in config.BANNED_WORDS)) + " 같은 말이 있으면 막는다(띄어 쓴 꼴도 찾는다).",
        "이미지 직종 확인: 예상 이미지의 파일 이름에 있는 직종이 세부 직종과 다를 때 뜬다.",
        "",
        "공공데이터 칸이 어디서 왔는지",
        "출처: 공공데이터포털 조달청 나라장터 계약정보서비스(공사). 개인 이름과 개인 전화번호는 받지 않는다.",
        "근무 위치: 계약별 공사서비스정보의 공사현장지역. 값이 없으면 현장명의 지명(없으면 기관 이름)으로 짐작한 시도를 '(추정)'을 붙여 적는다.",
        "기업 전화번호, 회사 주소, 홈페이지: 회사 대표 정보다. 조달업체 기본정보 API나 회사 공식 홈페이지에서 확인한 값이며, 없으면 비어 있다. 홈페이지 칸에 이메일 주소가 들어온 것은 비운다.",
        "",
        "필요 인력은 공공 API에 없어서 아래처럼 계산한 추정이다. 통화 준비용이고 공고에는 쓰지 않는다.",
        f"연인원(추정) = 계약금액 ÷ 1.1 × 노무비율 {config.LABOR_RATE:.0%} ÷ 하루 평균 노임 {config.AVG_DAILY_WAGE:,}원",
        f"하루 인원(추정) = 연인원 ÷ (착공일~준공일 달력일수 × 작업일 비율 {config.WORKDAY_RATIO:.2f})",
        "직종(추정) = 공종·업종·현장명에 나오는 말로 짐작한 직종을 직직직 세부 직종 이름으로 적은 것.",
        "장기계속공사는 총 계약금액과 총 준공일로 계산하므로 이번 차수의 실제 인원과 다를 수 있다.",
        "",
        "올리기 전에 꼭 지킬 것",
        "1. 공고는 직직직 관리자 계정에서 올린다(기업이 직접 올리지 않는다). 그래서 업체의 게재 동의를 받은 줄만 올리고, 구인 업체가 누구인지 보이도록 추가 사항의 '구인 업체: ○○' 부분을 지우지 않는다.",
        "2. 업체가 통화에서 직접 말한 직종·인원·일급·작업일·근무시간·주소만 올린다. 추정값을 통화 칸에 옮기지 않는다. 지어낸 값으로 올리면 거짓 구인광고가 될 수 있다(직업안정법 제34조).",
        "3. 담당자 이름·전화번호에는 구인 업체 담당자의 것을 적는다. 본인이 공고에 실어도 된다고 한 것만 적는다(개인정보 보호법 제15조). 이 칸을 채운 파일은 GitHub에 올리지 않는다.",
        "4. 구인 업체 이름이 공고에 보여야 한다. 프로젝트 설명 맨 앞의 '시공 ○○'을 지우지 않는다. 추가 사항에는 '구인 업체: 실제 고용 회사 (사업자등록번호)'가 들어간다.",
        f"5. 일급은 최저임금 이상이어야 한다(직업안정법 제25조). 화면의 일급 기본값 82,560원은 2026년 값이라 2027년 작업일에는 쓸 수 없다(8시간 {config.MIN_DAILY_WAGE:,}원부터).",
        "6. 제목과 추가 사항에 성별·나이·출신 지역·국적 같은 조건을 적지 않는다(남녀고용평등법 제7조, 고령자고용법 제4조의4, 고용정책기본법 제7조).",
        "7. 직직직은 공고를 싣기만 한다. 특정 구직자를 골라 업체에 소개하거나 취업을 추천하지 않는다(직업소개는 따로 등록이 필요하다).",
        "8. 예상 이미지를 올릴 때는 추가 사항의 '현장 이미지는 AI로 만든 예상 이미지이며 실제 현장과 다를 수 있습니다'를 지우지 않는다.",
        "이 점검은 조문을 바탕으로 만든 것이고 법률 자문이 아니다. 처음 올리기 전에 노무사나 변호사의 확인을 받는다.",
    ]


def write(out_dir, stamp, chosen, everything, images=True, image_dir=None, photo_dir=None):
    """GitHub에서 볼 표(md), 엑셀(xlsx), 등록 창에 올릴 이미지 묶음(zip)을 쓴다.

    chosen은 공고를 올릴 수 있는 현장, everything은 거르기 전 전체다.
    돌려주는 것: {"그림 줄": 그림이 들어간 줄 수, "이미지": zip에 든 파일 수, "업체 사진": 업체 사진을 쓴 줄 수}.
    """
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"call_list_{stamp}.md").write_text(
        to_markdown(chosen, stamp), encoding="utf-8"
    )
    pictures, gallery = write_xlsx(
        out_dir / f"call_list_{stamp}.xlsx", chosen, everything,
        images=images, image_dir=image_dir, photo_dir=photo_dir,
    )
    return pack_images(out_dir, stamp, pictures, gallery)


def pack_images(out_dir, stamp, pictures, gallery):
    """엑셀에 쓴 그림의 원본을 images_날짜.zip으로 묶고 요약을 돌려준다."""
    files = [p.path for p in gallery] + [p.path for p in pictures.values()]
    count = site_images.write_zip(Path(out_dir) / f"images_{stamp}.zip", files) if files else 0
    photos = sum(1 for p in pictures.values() if p.kind == site_images.PHOTO)
    if photos:
        print(f"업체 사진이 {photos}줄에 들어갔다. 이 엑셀과 zip은 GitHub에 올리지 않는다.")
    return {"그림 줄": len(pictures), "이미지": count, "업체 사진": photos}
