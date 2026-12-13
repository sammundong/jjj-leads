"""2단계: 상위 리드를 노션 DB에 올린다. 전화번호·담당자 열은 만들지 않는다."""
import os
import sys
import time
from datetime import date, timedelta

import requests

from . import config, select

API = "https://api.notion.com/v1"
VERSION = "2022-06-28"
MAX_TRIES = 4

SCHEMA = {
    "원청": {"title": {}},
    "현장명": {"rich_text": {}},
    "규모": {"number": {"format": "won"}},
    "계약일": {"date": {}},
    "발주기관": {"rich_text": {}},
    "점수": {"number": {}},
    "상태": {
        "select": {
            "options": [
                {"name": "전화 전", "color": "gray"},
                {"name": "통화함", "color": "blue"},
                {"name": "다시 걸기", "color": "yellow"},
                {"name": "제외", "color": "red"},
            ]
        }
    },
    "출처": {"url": {}},
    "계약번호": {"rich_text": {}},
    "발행일": {"date": {}},
}


class Client:
    def __init__(self, token, parent_id, session=None):
        self.parent_id = parent_id
        self.session = session or requests.Session()
        self.session.headers.update(
            {"Authorization": f"Bearer {token}", "Notion-Version": VERSION}
        )

    def call(self, method, path, body=None):
        """429는 조금 쉬었다 다시 보낸다. 그 밖의 오류는 중복 생성을 막으려고 바로 멈춘다."""
        for _ in range(MAX_TRIES):
            res = self.session.request(method, API + path, json=body, timeout=30)
            if res.status_code != 429:
                break
            time.sleep(float(res.headers.get("Retry-After", 1)))
        if res.status_code >= 400:
            try:
                err = res.json()
            except ValueError:
                err = {}
            raise RuntimeError(
                f"노션 오류 {res.status_code} {err.get('code', '')}: {err.get('message', '')}"
            )
        return res.json()


def from_env():
    token = os.environ.get("NOTION_TOKEN", "").strip()
    parent = os.environ.get("NOTION_PARENT_PAGE_ID", "").strip()
    missing = [
        name
        for name, value in (("NOTION_TOKEN", token), ("NOTION_PARENT_PAGE_ID", parent))
        if not value
    ]
    if missing:
        sys.exit(f"환경변수 {', '.join(missing)}가 없습니다.")
    return Client(token, parent)


def ensure_database(client):
    """부모 페이지 아래의 리드 DB를 찾고, 없으면 만든다."""
    cursor = ""
    while True:
        query = "?page_size=100" + (f"&start_cursor={cursor}" if cursor else "")
        data = client.call("GET", f"/blocks/{client.parent_id}/children{query}")
        for block in data["results"]:
            if (
                block.get("type") == "child_database"
                and block["child_database"].get("title") == config.NOTION_DB_TITLE
            ):
                return block["id"]
        if not data.get("has_more"):
            break
        cursor = data["next_cursor"]
    created = client.call(
        "POST",
        "/databases",
        {
            "parent": {"type": "page_id", "page_id": client.parent_id},
            "title": [{"type": "text", "text": {"content": config.NOTION_DB_TITLE}}],
            "properties": SCHEMA,
        },
    )
    return created["id"]


def _plain(prop):
    parts = (prop or {}).get("rich_text") or (prop or {}).get("title") or []
    return "".join(p.get("plain_text", "") for p in parts)


def recent_rows(client, db_id, today):
    """지난 8주 안에 올린 행을 돌려준다."""
    since = (today - timedelta(days=config.LEDGER_WINDOW_DAYS)).isoformat()
    body = {
        "page_size": 100,
        "filter": {"property": "발행일", "date": {"on_or_after": since}},
    }
    rows = []
    while True:
        data = client.call("POST", f"/databases/{db_id}/query", body)
        for page in data["results"]:
            props = page["properties"]
            issued = (props.get("발행일") or {}).get("date") or {}
            rows.append(
                {
                    "원청": _plain(props.get("원청")),
                    "현장명": _plain(props.get("현장명")),
                    "발행일": (issued.get("start") or "")[:10],
                }
            )
        if not data.get("has_more"):
            return rows
        body["start_cursor"] = data["next_cursor"]


def pick(leads, rows, today, limit=config.NOTION_TOP):
    """점수순 리드에서 새로 올릴 것만 고른다. 한 업체는 한 번만 올린다.

    같은 날 다시 실행하면 limit에서 모자란 만큼만 채운다.
    """
    left = limit - sum(r["발행일"] == today.isoformat() for r in rows)
    used = {r["원청"] for r in rows}
    out = []
    for x in select.drop_recent(leads, {r["현장명"] for r in rows}):
        if len(out) >= left:
            break
        if x["원청"] in used:
            continue
        used.add(x["원청"])
        out.append(x)
    return out


def _text(value):
    return [{"type": "text", "text": {"content": str(value)[:2000]}}] if value else []


def _valid_date(value):
    try:
        return date.fromisoformat(value).isoformat()
    except (TypeError, ValueError):
        return None


def to_properties(lead, today):
    props = {
        "원청": {"title": _text(lead["원청"])},
        "현장명": {"rich_text": _text(lead["현장명"])},
        "규모": {"number": lead["규모"]},
        "발주기관": {"rich_text": _text(lead["발주기관"])},
        "점수": {"number": lead["점수"]},
        "상태": {"select": {"name": "전화 전"}},
        "출처": {"url": lead["출처"] or None},
        "계약번호": {"rich_text": _text(lead["untyCntrctNo"])},
        "발행일": {"date": {"start": today.isoformat()}},
    }
    day = _valid_date(lead["날짜"])
    if day:
        props["계약일"] = {"date": {"start": day}}
    return props


def publish(client, leads, today):
    db_id = ensure_database(client)
    chosen = pick(leads, recent_rows(client, db_id, today), today)
    for lead in chosen:
        client.call(
            "POST",
            "/pages",
            {"parent": {"database_id": db_id}, "properties": to_properties(lead, today)},
        )
    return len(chosen)
