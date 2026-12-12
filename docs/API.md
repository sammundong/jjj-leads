# API 명세 정리 (0단계)

공공데이터포털 상세 페이지의 Swagger 명세를 2026-12-12에 읽고 정리했다.
실제 응답으로 확인한 내용은 `docs/PROBE_RESULT.md`에 따로 기록한다(probe 실행 후 생성).

## 1. 건축HUB 건축인허가 기본개요

- 데이터: 국토교통부_건축HUB_건축인허가정보 서비스 (ID 15136267)
- 주소: `https://apis.data.go.kr/1613000/ArchPmsHubService/getApBasisOulnInfo` (GET)
- 심의: 개발·운영 모두 자동승인. 개발계정 트래픽 하루 10,000건
- 참고문서: `OpenAPI활용가이드-_건축HUB_건축인허가_1.0.zip`

### 요청 파라미터

| 이름 | 필수 | 설명 |
|---|---|---|
| serviceKey | 필수 | 인증키 |
| sigunguCd | 필수 | 시군구코드 (5자리) |
| bjdongCd | 필수 | 법정동코드 (5자리) |
| platGbCd | 선택 | 대지구분코드 (0: 대지, 1: 산, 2: 블록) |
| bun | 선택 | 번 |
| ji | 선택 | 지 |
| startDate | 선택 | 검색시작일 (YYYYMMDD) |
| endDate | 선택 | 검색종료일 (YYYYMMDD) |
| _type | 선택 | xml 또는 json (생략하면 xml) |
| numOfRows | 선택 | 한 페이지 결과 수 |
| pageNo | 선택 | 페이지 번호 |

### 응답 필드 (body.items.item)

| 필드 | 뜻 | 쓰임 |
|---|---|---|
| platPlc | 대지위치 | 현장 주소 |
| bldNm | 건물명 | 현장명 |
| sigunguCd, bjdongCd | 시군구코드, 법정동코드 | 지역 필터 |
| totArea | 연면적(㎡) | 규모 (1,000㎡ 이상) |
| realStcnsDay | 실제착공일 | 최근성 (60일 이내) |
| stcnsSchedDay | 착공예정일 | 참고 |
| stcnsDelayDay | 착공연기일 | 참고 |
| archPmsDay | 건축허가일 | 참고 |
| useAprDay | 사용승인일 | 값이 있으면 이미 준공 |
| crtnDay | 생성일자 | 참고 |
| mgmPmsrgstPk | 관리허가대장PK | 중복 제거 키 |
| archGbCd, archGbCdNm | 건축구분 (신축, 증축 등) | 참고 |
| mainPurpsCd, mainPurpsCdNm | 주용도 | 참고 |
| platArea, archArea, bcRat, vlRat, vlRatEstmTotArea | 대지면적, 건축면적, 건폐율, 용적률, 용적률산정연면적 | 쓰지 않음 |
| mainBldCnt, atchBldDongCnt, hhldCnt, hoCnt, fmlyCnt, totPkngCnt | 건축물 수, 세대·호·가구 수, 주차 수 | 쓰지 않음 |
| platGbCd, bun, ji, splotNm, block, lot | 지번 정보 | 쓰지 않음 |
| jimokCd(Nm), jiyukCd(Nm), jiguCd(Nm), guyukCd(Nm) | 지목, 지역, 지구, 구역 | 쓰지 않음 |
| rnum | 순번 | 쓰지 않음 |

### 확인된 사실과 남은 의문

- **건축주·시공사 필드가 없다.** 개인정보가 들어올 필드는 없지만, '원청' 열을 이 API로는 채울 수 없다.
- **bjdongCd가 필수로 적혀 있다.** 시군구 단위 조회가 되는지 probe에서 확인한다. 안 되면 법정동 코드 목록이 필요하다.
- **startDate, endDate가 어느 날짜 기준인지 명세에 없다.** probe 응답의 날짜 필드로 추정한다.

## 2. 나라장터 계약정보서비스 (공사)

- 데이터: 조달청_나라장터 계약정보서비스 (ID 15129427)
- 기본 주소: `https://apis.data.go.kr/1230000/ao/CntrctInfoService`
- 조회 기간: 모든 오퍼레이션에서 7일 이내 (포털 공지, 2026-11-10부터)

### 2-1. 검색조건별 공사 계약: `/getCntrctInfoListCnstwkPPSSrch`

| 이름 | 필수 | 설명 |
|---|---|---|
| serviceKey | 필수 | 인증키 |
| pageNo | 필수 | 페이지 번호 |
| numOfRows | 필수 | 한 페이지 결과 수 |
| inqryDiv | 필수 | 조회구분 (값의 뜻은 probe에서 확인, 명세 예시는 1) |
| type | 선택 | json |
| inqryBgnDate | 선택 | 조회시작일자 (YYYYMMDD) |
| inqryEndDate | 선택 | 조회종료일자 (YYYYMMDD) |
| insttDivCd, insttClsfcCd, insttCd, insttNm | 선택 | 기관 구분·분류·코드·이름 |
| cnsttyNm | 선택 | 공종명 |
| cnstwkNm | 선택 | 공사명 |
| cntrctMthdCd, cntrctDivCd | 선택 | 계약방법코드, 계약구분코드 |
| reqNo, ntceNo, dcsnCntrctNo, cntrctRefNo | 선택 | 요청번호, 공고번호, 확정계약번호, 계약참조번호 |

응답 필드:

| 필드 | 뜻 | 처리 |
|---|---|---|
| untyCntrctNo | 통합계약번호 | 중복 제거 키, 2-2 조회 키 |
| cnstwkNm | 공사명 | 현장명 |
| cntrctCnclsDate, cntrctDate | 계약체결일자, 계약일자 | 최근성 |
| totCntrctAmt, thtmCntrctAmt | 총계약금액, 금차계약금액 | 규모 |
| cntrctInsttCd, cntrctInsttNm | 계약기관 코드·이름 | 발주처 |
| dminsttList | 수요기관목록 | 발주처 |
| corpList | 업체목록 | 원청 업체명만 뽑고 나머지는 버림 |
| cntrctDtlInfoUrl, cntrctInfoUrl | 계약 상세·정보 URL | 출처 |
| cbgnDate, thtmCcmpltDate, ttalCcmpltDate | 착공일자, 금차·총 준공일자 | 참고 |
| cntrctPrd, cmmnCntrctYn, lngtrmCtnuDivNm | 계약기간, 공동계약여부, 장기계속구분 | 참고 |
| pubPrcrmntLrgClsfcNm, pubPrcrmntMidClsfcNm, pubPrcrmntClsfcNo, pubPrcrmntClsfcNm | 공공조달 분류 | 참고 |
| **cntrctInsttOfclNm** | 계약기관담당자명 | **개인정보, 저장 전 삭제** |
| **cntrctInsttOfclTelNo** | 계약기관담당자전화번호 | **개인정보, 저장 전 삭제** |
| **cntrctInsttOfclFaxNo** | 계약기관담당자팩스번호 | **저장 전 삭제** |
| cntrctInsttChrgDeptNm, cntrctInsttJrsdctnDivNm | 담당부서명, 소관구분명 | 쓰지 않음 |
| baseLawNm, baseDtls, grntymnyRate, payDivNm, dfrcmpnstRt, prcesChangeAplBssCd(Nm), cntrctCnclsMthdNm, d2bMngPrearngAmt, crdtrNm | 근거법률, 보증금률 등 | 쓰지 않음 |
| reqNo, ntceNo, cntrctRefNo, rgstDt, chgDt | 번호·일시 | 쓰지 않음 |

### 2-2. 공사서비스정보: `/getCntrctInfoListCnstwkServcInfo`

| 이름 | 필수 | 설명 |
|---|---|---|
| serviceKey, pageNo, numOfRows | 필수 | 공통 |
| untyCntrctNo | 필수 | 통합계약번호 |
| type | 선택 | json |

응답 필드: `untyCntrctNo`(통합계약번호), `srvceSno`(서비스순번), `rprsntYn`(대표여부), `indstrytyNm`(업종명), `cnstrtsiteRgnNm`(공사현장지역명), `cnstwkAmt`(공사금액), `rltnCorpNm`(관련업체명)

### 2-3. 기간별 공사 계약: `/getCntrctInfoListCnstwk`

`inqryDiv`, `inqryBgnDt`, `inqryEndDt`(YYYYMMDDHHMM), `untyCntrctNo`로 조회한다. 응답 필드는 2-1과 거의 같다. v0에서는 2-1을 쓴다.

### 확인된 사실과 남은 의문

- **공사현장지역명은 2-2에만 있다.** 2-2는 계약번호 1건씩만 조회할 수 있어서, 7일치 전국 공사 계약 건수만큼 호출해야 한다. probe에서 7일치 건수를 확인한다.
- **corpList의 구조가 명세에 없다.** 대표자 이름이 들어 있을 수 있어, 구조를 확인하기 전까지 사람 이름처럼 보이는 값은 가린다.
- `inqryDiv` 값의 뜻이 명세에 없다.
