"""설정 상수. 지역 제한 없이 전국 공사계약을 넓게 모은다."""

# API 주소
G2B_BASE = "https://apis.data.go.kr/1230000/ao/CntrctInfoService"
G2B_CNSTWK_SEARCH = "/getCntrctInfoListCnstwkPPSSrch"
G2B_CNSTWK_SERVC = "/getCntrctInfoListCnstwkServcInfo"  # 계약 1건씩: 공사현장지역명, 업종명

# 조달업체 기본정보(회사 대표번호·주소·홈페이지).
# "조달청_나라장터 사용자정보 서비스"(15129466), 2026-12-13 활용신청·자동승인. 하루 10,000번.
# 주소와 응답 필드 이름(bizno, telNo, adrs, dtlAdrs, hmpgAdrs)은 포털의 명세에서 확인했다.
CORP_BASE = "https://apis.data.go.kr/1230000/ao/UsrInfoService02"
CORP_BASIC_INFO = "/getPrcrmntCorpBasicInfo02"
# 조회구분 값의 뜻은 명세에 없다. 사업자등록번호 조회가 되는 값을 찾을 때까지 차례로 써 본다.
CORP_INQRY_DIVS = ("3", "1", "2")

# 현장지역·업종을 조회할 리드 수 (5억~300억 범위에서 점수 높은 순). 1건에 호출 1번.
SITE_INFO_MAX = 200

# 공고를 올릴 수 있는 현장 기준 (leads/postable.py).
# 사용자가 2026-12-20에 전국으로 바꿨다(직직직은 전국 현장의 공고를 받는다).
# False로 두면 2026-12-13 기준대로 아래 REGION_*의 부울경만 남긴다.
REGION_ALL = True
REGION_SIDO = ("부산", "울산", "경남")  # build.guess_region이 돌려주는 이름
REGION_WORDS = ("부산", "울산", "경남", "경상남도")  # 현장지역·현장명에서 찾는 말
REGION_CITIES = (  # 경남 시군. 다른 지역 지명과 겹치는 남해·고성은 뺐다. 산청은 "익산청"에 걸려 "산청군"으로 쓴다.
    "창원", "김해", "양산", "진주", "거제", "통영", "사천", "밀양",
    "함안", "창녕", "하동", "산청군", "함양", "거창", "합천", "의령",
)
MIN_DAYS_LEFT = 14  # 준공까지 이만큼도 안 남은 현장은 공고를 올릴 틈이 없다고 보고 뺀다
SHEET_MAX = 200  # 엑셀 '현장 목록'에 넣을 최대 현장 수 (점수 높은 순). 현장지역을 조회하는 수(SITE_INFO_MAX)와 맞췄다
NO_LABOR_WORDS = ("감리", "용역", "구매", "납품", "임차", "관급자재")  # 일용 인력이 거의 안 드는 계약

# 인력 추정에 쓰는 가정값. 공식 수치가 바뀌면 여기만 고친다.
LABOR_RATE = 0.27  # 공사금액 중 노무비 비율 (고용노동부 건설업 노무비율 고시의 일반 건설공사 값으로 알고 있는 수치, 원문 미확인)
AVG_DAILY_WAGE = 279_988  # 건설업 전체 직종 하루 평균 노임(원). 2026년 상반기 시중노임단가로 알려진 값, 원문 미확인
WORKDAY_RATIO = 22 / 30  # 달력일 중 실제 작업일 비율

# 엑셀 '등록 점검' 칸이 일급을 견주는 값(원). 2027년 최저임금 시급 10,700원 × 8시간.
# 2026-12-20부터 모으는 현장은 작업일이 거의 2027년이라 2027년 값을 쓴다(2026년은 10,320원 × 8 = 82,560원).
# 직직직 '새 모집공고 등록' 화면의 일급 기본값은 82,560원(2026년 값)이니 2027년 작업일에는 그대로 두면 안 된다.
# 해마다 8월에 고시되는 다음 해 최저임금으로 고친다.
MIN_HOURLY_WAGE = 10_700
MIN_DAILY_WAGE = MIN_HOURLY_WAGE * 8  # 85,600원

# 수집 범위
COLLECT_DAYS = 7  # 최근 며칠 계약
NUM_ROWS = 100  # 한 페이지 결과 수 (API 상한 내)
MAX_PAGES = 200  # 안전장치: 최대 페이지 수 (NUM_ROWS*MAX_PAGES 건까지)

# 점수 가중치
W_SIZE = 0.6  # 규모(계약금액)
W_RECENCY = 0.4  # 최근성

# 상위 몇 개를 파일에 남길지. 0이면 전부 남긴다(최대한 많이).
TOP_N = 0

# 전화 목록과 노션에 올릴 공사 규모 (원). 전체 파일에는 적용하지 않는다.
CALL_MIN_WON = 500_000_000  # 5억
CALL_MAX_WON = 30_000_000_000  # 300억

# 노션에 한 번에 올릴 업체 수 (매주 전화할 곳)
NOTION_TOP = 20
NOTION_DB_TITLE = "영업 리드"

# 지난 몇 일 내 발행한 현장은 중복으로 본다
LEDGER_WINDOW_DAYS = 56

# 조회구분(명세 예시값). probe에서 정상 동작 확인됨.
INQRY_DIV = "1"

# data.go.kr 연결 안정화: 페이지 사이 간격(초), 페이지별 재시도 횟수·백오프(초)
PAGE_DELAY = 0.3
PAGE_RETRIES = 4
RETRY_BACKOFF = 1.5
