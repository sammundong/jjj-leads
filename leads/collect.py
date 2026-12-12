"""나라장터 공사계약을 전국 범위로 수집한다. 저장 전 redact를 거친다."""
import os
import sys
from datetime import datetime, timedelta, timezone
from urllib.parse import quote, unquote

import requests

from . import config
from .redact import redact

KST = timezone(timedelta(hours=9))


def api_key():
    key = os.environ.get("DATA_GO_KR_KEY", "").strip()
    if not key:
        sys.exit("환경변수 DATA_GO_KR_KEY가 없습니다.")
    return unquote(key) if "%" in key else key


def _scrub(text, key):
    for secret in (key, quote(key, safe="")):
        text = text.replace(secret, "***")
    return text


def _items(body):
    if not isinstance(body, dict):
        return None, []
    inner = body.get("response", body).get("body", {}) or {}
    items = inner.get("items") or []
    if isinstance(items, dict):
        items = items.get("item") or []
    if isinstance(items, dict):
        items = [items]
    return inner.get("totalCount"), items


def collect_contracts(key, days=config.COLLECT_DAYS, max_pages=config.MAX_PAGES):
    """최근 days일 공사계약을 페이지 단위로 모아 redact한 항목 목록을 돌려준다."""
    today = datetime.now(KST).date()
    params = {
        "serviceKey": key,
        "inqryDiv": config.INQRY_DIV,
        "inqryBgnDate": (today - timedelta(days=days - 1)).strftime("%Y%m%d"),
        "inqryEndDate": today.strftime("%Y%m%d"),
        "type": "json",
        "numOfRows": config.NUM_ROWS,
    }
    url = config.G2B_BASE + config.G2B_CNSTWK_SEARCH
    collected = []
    total = None
    for page in range(1, max_pages + 1):
        res = requests.get(url, params={**params, "pageNo": page}, timeout=30)
        res.raise_for_status()
        try:
            body = res.json()
        except ValueError:
            raise RuntimeError(_scrub(res.text[:300], key))
        total, items = _items(body)
        if not items:
            break
        collected.extend(redact(it) for it in items)
        if total is not None and len(collected) >= int(total):
            break
    return collected, total
