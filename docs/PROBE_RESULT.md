# probe 결과 (2026-12-12)

## 건축HUB: 시군구만 + 최근 60일
- HTTP: 200, 결과: 00 NORMAL SERVICE
- 총 건수: None, 이번 응답 항목: 0, 필드 수: 0
- 응답 예시: tests/fixtures/hub_sigungu_only.json

## 건축HUB: 시군구 + 법정동 + 최근 60일
- HTTP: 200, 결과: 00 NORMAL SERVICE
- 총 건수: 17, 이번 응답 항목: 10, 필드 수: 42
- 응답 예시: tests/fixtures/hub_with_bjdong.json
- 필드: archArea, archGbCd, archGbCdNm, archPmsDay, atchBldDongCnt, bcRat, bjdongCd, bldNm, block, bun, crtnDay, fmlyCnt, guyukCd, guyukCdNm, hhldCnt, hoCnt, ji, jiguCd, jiguCdNm, jimokCd, jimokCdNm, jiyukCd, jiyukCdNm, lot, mainBldCnt, mainPurpsCd, mainPurpsCdNm, mgmPmsrgstPk, platArea, platGbCd, platPlc, realStcnsDay, rnum, sigunguCd, splotNm, stcnsDelayDay, stcnsSchedDay, totArea, totPkngCnt, useAprDay, vlRat, vlRatEstmTotArea

## 건축HUB: 시군구 + 법정동, 날짜 없음
- HTTP: 200, 결과: 00 NORMAL SERVICE
- 총 건수: 3509, 이번 응답 항목: 10, 필드 수: 42
- 응답 예시: tests/fixtures/hub_with_bjdong_nodate.json
- 필드: archArea, archGbCd, archGbCdNm, archPmsDay, atchBldDongCnt, bcRat, bjdongCd, bldNm, block, bun, crtnDay, fmlyCnt, guyukCd, guyukCdNm, hhldCnt, hoCnt, ji, jiguCd, jiguCdNm, jimokCd, jimokCdNm, jiyukCd, jiyukCdNm, lot, mainBldCnt, mainPurpsCd, mainPurpsCdNm, mgmPmsrgstPk, platArea, platGbCd, platPlc, realStcnsDay, rnum, sigunguCd, splotNm, stcnsDelayDay, stcnsSchedDay, totArea, totPkngCnt, useAprDay, vlRat, vlRatEstmTotArea

## 나라장터: 공사 계약 최근 7일
- HTTP: 200, 결과: 00 정상
- 총 건수: 18060, 이번 응답 항목: 10, 필드 수: 43
- 응답 예시: tests/fixtures/g2b_cnstwk_list.json
- 필드: baseDtls, baseLawNm, bsnsDivNm, cbgnDate, chgDt, cmmnCntrctYn, cnstwkNm, cntrctCnclsDate, cntrctCnclsMthdNm, cntrctDate, cntrctDtlInfoUrl, cntrctInfoUrl, cntrctInsttCd, cntrctInsttChrgDeptNm, cntrctInsttJrsdctnDivNm, cntrctInsttNm, cntrctInsttOfclFaxNo, cntrctInsttOfclNm, cntrctInsttOfclTelNo, cntrctPrd, cntrctRefNo, corpList, crdtrNm, dcsnCntrctNo, dfrcmpnstRt, dminsttList, grntymnyRate, lngtrmCtnuDivNm, ntceNo, payDivNm, prcesChangeAplBssCd, prcesChangeAplBssNm, pubPrcrmntClsfcNm, pubPrcrmntClsfcNo, pubPrcrmntLrgClsfcNm, pubPrcrmntMidClsfcNm, reqNo, rgstDt, thtmCcmpltDate, thtmCntrctAmt, totCntrctAmt, ttalCcmpltDate, untyCntrctNo

## 나라장터: 공사서비스정보 1건
- HTTP: 200, 결과: 00 정상
- 총 건수: 0, 이번 응답 항목: 0, 필드 수: 0
- 응답 예시: tests/fixtures/g2b_cnstwk_servc_info.json
