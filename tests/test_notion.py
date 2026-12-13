from datetime import date

import pytest

from leads import config, notion
from leads.build import parse_prime_corp

TODAY = date(2026, 12, 14)


def _lead(corp, site, no="1", day="2026-12-11"):
    return {
        "원청": corp, "현장명": site, "규모": 100, "날짜": day, "점수": 0.5,
        "발주기관": "부산광역시", "출처": "https://example.com", "untyCntrctNo": no,
    }


class FakeClient:
    """노션 호출을 흉내 낸다. 만든 DB와 행을 기억한다."""

    def __init__(self):
        self.parent_id = "parent"
        self.has_db = False
        self.pages = []

    def call(self, method, path, body=None):
        if path.startswith("/blocks/"):
            block = {
                "id": "db", "type": "child_database",
                "child_database": {"title": config.NOTION_DB_TITLE},
            }
            return {"results": [block] if self.has_db else [], "has_more": False}
        if path == "/databases":
            assert not self.has_db
            self.has_db = True
            return {"id": "db"}
        if path == "/databases/db/query":
            return {"results": [{"properties": self._stored(p)} for p in self.pages],
                    "has_more": False}
        assert path == "/pages"
        self.pages.append(body["properties"])
        return {}

    @staticmethod
    def _stored(props):
        def plain(parts):
            return [{"plain_text": p["text"]["content"]} for p in parts]

        return {
            "원청": {"title": plain(props["원청"]["title"])},
            "현장명": {"rich_text": plain(props["현장명"]["rich_text"])},
            "발행일": props["발행일"],
        }


def test_masked_cell_is_not_a_company():
    corp = "[1^주계약업체^[가림]^큰건설 주식회사^[가림]^대한민국^60^]"
    assert parse_prime_corp(corp) == "큰건설 주식회사"
    assert parse_prime_corp("[1^주계약업체^단독^[가림]^[가림]^대한민국^100^]") == ""


def test_pick_one_site_per_company():
    leads = [_lead("A", "x"), _lead("A", "y"), _lead("B", "z")]
    assert [x["현장명"] for x in notion.pick(leads, [], TODAY)] == ["x", "z"]


def test_pick_skips_recent_company_and_site():
    rows = [{"원청": "A", "현장명": "x", "발행일": "2026-12-07"}]
    leads = [_lead("A", "new"), _lead("B", "x"), _lead("C", "z")]
    assert [x["원청"] for x in notion.pick(leads, rows, TODAY)] == ["C"]


def test_publish_creates_db_once_and_rerun_adds_nothing():
    client = FakeClient()
    leads = [_lead(f"업체{i}", f"현장{i}", str(i)) for i in range(50)]
    assert len(notion.publish(client, leads, TODAY)) == config.NOTION_TOP
    assert notion.publish(client, leads, TODAY) == []
    assert len(client.pages) == config.NOTION_TOP


def test_properties_match_schema_and_skip_bad_date():
    props = notion.to_properties(_lead("A", "x"), TODAY)
    assert set(props) == set(notion.SCHEMA)
    assert "계약일" not in notion.to_properties(_lead("A", "x", day=""), TODAY)


def test_schema_has_no_contact_columns():
    assert not [k for k in notion.SCHEMA if any(w in k for w in ("전화번호", "연락처", "담당자", "이메일"))]


def test_from_env_names_missing_settings(monkeypatch):
    monkeypatch.delenv("NOTION_TOKEN", raising=False)
    monkeypatch.delenv("NOTION_PARENT_PAGE_ID", raising=False)
    with pytest.raises(SystemExit, match="NOTION_TOKEN, NOTION_PARENT_PAGE_ID"):
        notion.from_env()
