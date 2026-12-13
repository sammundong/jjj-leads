"""설정 상수. 지역 제한 없이 전국 공사계약을 넓게 모은다."""

# API 주소
G2B_BASE = "https://apis.data.go.kr/1230000/ao/CntrctInfoService"
G2B_CNSTWK_SEARCH = "/getCntrctInfoListCnstwkPPSSrch"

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
