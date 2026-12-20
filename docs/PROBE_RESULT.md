# probe 결과 (2026-12-20)

## 건축HUB: 시군구만 + 최근 60일
- HTTP: None, 결과: ConnectTimeout: HTTPSConnectionPool(host='apis.data.go.kr', port=443): Max retries exceeded with url: /1613000/ArchPmsHubService/getApBasisOulnInfo?serviceKey=***&sigunguCd=26350&_type=json&numOfRows=
- 총 건수: None, 이번 응답 항목: 0, 필드 수: 0
- 응답 예시: tests/fixtures/hub_sigungu_only.json

## 건축HUB: 시군구 + 법정동 + 최근 60일
- HTTP: None, 결과: ConnectTimeout: HTTPSConnectionPool(host='apis.data.go.kr', port=443): Max retries exceeded with url: /1613000/ArchPmsHubService/getApBasisOulnInfo?serviceKey=***&sigunguCd=26350&_type=json&numOfRows=
- 총 건수: None, 이번 응답 항목: 0, 필드 수: 0
- 응답 예시: tests/fixtures/hub_with_bjdong.json

## 건축HUB: 시군구 + 법정동, 날짜 없음
- HTTP: None, 결과: ConnectTimeout: HTTPSConnectionPool(host='apis.data.go.kr', port=443): Max retries exceeded with url: /1613000/ArchPmsHubService/getApBasisOulnInfo?serviceKey=***&sigunguCd=26350&_type=json&numOfRows=
- 총 건수: None, 이번 응답 항목: 0, 필드 수: 0
- 응답 예시: tests/fixtures/hub_with_bjdong_nodate.json

## 나라장터: 공사 계약 최근 7일
- HTTP: None, 결과: ConnectTimeout: HTTPSConnectionPool(host='apis.data.go.kr', port=443): Max retries exceeded with url: /1230000/ao/CntrctInfoService/getCntrctInfoListCnstwkPPSSrch?serviceKey=***&inqryDiv=1&inqryBgnDat
- 총 건수: None, 이번 응답 항목: 0, 필드 수: 0
- 응답 예시: tests/fixtures/g2b_cnstwk_list.json

## 나라장터: 공사서비스정보 1건
- 계약 목록이 비어 호출하지 않음
