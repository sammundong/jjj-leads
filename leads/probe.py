"""0단계: 각 API를 한 번씩 호출해 응답 예시와 건수를 남긴다.

인증키는 환경변수 DATA_GO_KR_KEY에서만 읽고, 주소·오류 문구에 섞여 나오지 않게 지운다.
"""
import json
import os
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote, unquote

import requests

from .redact import redact

KST = timezone(timedelta(hours=9))
ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "tests" / "fixtures"
REPORT = ROOT / "docs" / "PROBE_RESULT.md"

HUB_URL = "https://apis.data.go.kr/1613000/ArchPmsHubService/getApBasisOulnInfo"
G2B_BASE = "https://apis.data.go.kr/1230000/ao/CntrctInfoService"

# 시험 호출 지역: 부산 해운대구. 법정동코드는 우동으로 알고 있는 값이며 probe로 확인한다.
SAMPLE_SIGUNGU = "26350"
SAMPLE_BJDONG = "10500"


def _key():
    key = os.environ.get("DATA_GO_KR_KEY", "").strip()
    if not key:
        sys.exit("환경변수 DATA_GO_KR_KEY가 없습니다.")
    # 포털의 '인코딩 키'를 넣었더라도 한 번만 인코딩되도록 원래 값으로 되돌린다
    return unquote(key) if "%" in key else key


def _scrub(text, key):
    for secret in (key, quote(key, safe="")):
        text = text.replace(secret, "***")
    return text


def _get(url, params, key):
    """(상태, 본문 또는 오류 문구)를 돌려준다. 키가 담긴 문자열은 밖으로 내보내지 않는다."""
    try:
        res = requests.get(url, params={"serviceKey": key, **params}, timeout=30)
    except requests.RequestException as exc:
        return None, _scrub(f"{type(exc).__name__}: {exc}", key)
    try:
        return res.status_code, res.json()
    except ValueError:
        return res.status_code, _scrub(res.text[:500], key)


def _items(body):
    """두 API의 응답에서 (총 건수, 항목 목록)을 꺼낸다."""
    if not isinstance(body, dict):
        return None, []
    inner = body.get("response", body).get("body", {}) or {}
    items = inner.get("items") or []
    if isinstance(items, dict):
        items = items.get("item") or []
    if isinstance(items, dict):
        items = [items]
    return inner.get("totalCount"), items


def _result_msg(body):
    if not isinstance(body, dict):
        return str(body)[:200]
    header = body.get("response", body).get("header", {}) or {}
    return f"{header.get('resultCode')} {header.get('resultMsg')}"


def _save(name, body):
    FIXTURES.mkdir(parents=True, exist_ok=True)
    data = redact(body if isinstance(body, (dict, list)) else {"raw": body})
    (FIXTURES / name).write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def run():
    key = _key()
    today = datetime.now(KST).date()
    lines = [f"# probe 결과 ({today.isoformat()})", ""]
    failed = False

    def record(label, status, body, fixture, required=True):
        nonlocal failed
        total, items = _items(body)
        _save(fixture, body)
        ok = status == 200 and isinstance(body, dict)
        failed = failed or (required and not ok)
        fields = sorted(items[0].keys()) if items else []
        lines.append(f"## {label}")
        lines.append(f"- HTTP: {status}, 결과: {_result_msg(body)}")
        lines.append(f"- 총 건수: {total}, 이번 응답 항목: {len(items)}, 필드 수: {len(fields)}")
        lines.append(f"- 응답 예시: tests/fixtures/{fixture}")
        if fields:
            lines.append(f"- 필드: {', '.join(fields)}")
        lines.append("")
        return items

    # 1) 건축HUB: 법정동 없이 시군구만으로 조회되는지
    hub_dates = {
        "startDate": (today - timedelta(days=60)).strftime("%Y%m%d"),
        "endDate": today.strftime("%Y%m%d"),
    }
    common = {"sigunguCd": SAMPLE_SIGUNGU, "_type": "json", "numOfRows": 10, "pageNo": 1}
    status, body = _get(HUB_URL, {**common, **hub_dates}, key)
    # 안 될 수도 있는 실험이라 실패해도 전체 실패로 치지 않는다
    record("건축HUB: 시군구만 + 최근 60일", status, body, "hub_sigungu_only.json", required=False)

    # 2) 건축HUB: 법정동 포함
    status, body = _get(HUB_URL, {**common, "bjdongCd": SAMPLE_BJDONG, **hub_dates}, key)
    record("건축HUB: 시군구 + 법정동 + 최근 60일", status, body, "hub_with_bjdong.json")

    # 3) 건축HUB: 법정동 포함, 날짜 조건 없음 (날짜 조건의 기준을 비교하려고)
    status, body = _get(HUB_URL, {**common, "bjdongCd": SAMPLE_BJDONG}, key)
    record("건축HUB: 시군구 + 법정동, 날짜 없음", status, body, "hub_with_bjdong_nodate.json")

    # 4) 나라장터: 최근 7일 공사 계약
    g2b = {
        "inqryDiv": 1,
        "inqryBgnDate": (today - timedelta(days=6)).strftime("%Y%m%d"),
        "inqryEndDate": today.strftime("%Y%m%d"),
        "type": "json",
        "numOfRows": 10,
        "pageNo": 1,
    }
    status, body = _get(f"{G2B_BASE}/getCntrctInfoListCnstwkPPSSrch", g2b, key)
    contracts = record("나라장터: 공사 계약 최근 7일", status, body, "g2b_cnstwk_list.json")

    # 5) 나라장터: 첫 계약의 공사서비스정보 (공사현장지역명)
    if contracts and contracts[0].get("untyCntrctNo"):
        params = {
            "untyCntrctNo": contracts[0]["untyCntrctNo"],
            "type": "json",
            "numOfRows": 10,
            "pageNo": 1,
        }
        status, body = _get(f"{G2B_BASE}/getCntrctInfoListCnstwkServcInfo", params, key)
        record("나라장터: 공사서비스정보 1건", status, body, "g2b_cnstwk_servc_info.json")
    else:
        lines += ["## 나라장터: 공사서비스정보 1건", "- 계약 목록이 비어 호출하지 않음", ""]
        failed = True

    REPORT.write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines))
    return 1 if failed else 0
