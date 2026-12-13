"""전화 목록 회사의 대표번호·주소·홈페이지를 채운다.

찾은 값은 corp_phones.csv에 쌓아 두고 다음 실행 때 다시 쓴다. 이 파일은 두 곳에서 채워진다.
  1. 조달업체 기본정보 API (사용자가 data.go.kr에서 활용신청을 해야 동작한다)
  2. Claude가 회사 공식 홈페이지 등을 검색해 직접 적어 넣은 줄 (README 참고)

회사 대표번호만 다룬다. 대표자 이름은 읽지 않고, 휴대전화(010 등)로 보이는 번호는 버린다.
"""
import csv
import re
import time
from datetime import date

import requests

from . import config
from .collect import _get_json, _items

COLS = ["사업자번호", "회사", "기업전화", "회사주소", "홈페이지", "출처", "확인일"]
_MOBILE = re.compile(r"^01\d")


def clean_phone(value):
    """회사 번호로 쓸 수 있으면 그대로, 휴대전화거나 번호가 아니면 빈 문자열."""
    text = str(value or "").strip()
    digits = re.sub(r"\D", "", text)
    if len(digits) < 8 or _MOBILE.match(digits):
        return ""
    return text


def load(path):
    """corp_phones.csv를 읽어 줄 목록으로 돌려준다. 없으면 빈 목록."""
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = [{c: (row.get(c) or "").strip() for c in COLS} for row in csv.DictReader(f)]
    for row in rows:
        row["기업전화"] = clean_phone(row["기업전화"])
    return [row for row in rows if row["회사"] or row["사업자번호"]]


def save(path, rows):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=COLS)
        writer.writeheader()
        writer.writerows(rows)


def find(rows, lead):
    """사업자번호가 같은 줄을 먼저, 없으면 회사 이름이 똑같은 줄을 찾는다."""
    number = lead.get("사업자번호")
    if number:
        for row in rows:
            if row["사업자번호"] == number:
                return row
    for row in rows:
        if row["회사"] and row["회사"] == lead.get("원청") and not (row["사업자번호"] and number):
            return row
    return None


def _digits(value):
    return re.sub(r"\D", "", str(value or ""))


def same_name(a, b):
    """'(주)가나건설'과 '가나건설 주식회사'를 같은 이름으로 본다."""
    def norm(text):
        return re.sub(r"주식회사|유한회사|\(주\)|\(유\)|㈜|\s", "", str(text or ""))
    return bool(norm(a)) and norm(a) == norm(b)


def to_row(lead, item, today):
    """API 응답 한 건에서 회사 정보만 고른다. 대표자 이름 등 다른 칸은 읽지 않는다."""
    address = " ".join(
        str(item.get(k) or "").strip() for k in ("adrs", "dtlAdrs") if item.get(k)
    )
    return {
        "사업자번호": lead.get("사업자번호") or _digits(item.get("bizno")),
        "회사": lead.get("원청", ""),
        "기업전화": clean_phone(item.get("telNo")),
        "회사주소": address,
        "홈페이지": str(item.get("hmpgAdrs") or "").strip(),
        "출처": "조달업체 기본정보 API",
        "확인일": today.isoformat(),
    }


_working_div = []  # 결과가 나온 조회구분 값을 기억해 다음 회사부터 그것만 쓴다


def fetch(key, lead, session, today):
    """사업자등록번호로 조회한다. 조회구분 값의 뜻이 명세에 없어 후보를 차례로 써 본다."""
    url = config.CORP_BASE + config.CORP_BASIC_INFO
    for div in _working_div or config.CORP_INQRY_DIVS:
        params = {
            "serviceKey": key, "inqryDiv": div, "bizno": lead["사업자번호"],
            "type": "json", "numOfRows": 5, "pageNo": 1,
        }
        _, items = _items(_get_json(session, url, params, key, retries=2))
        # 다른 회사가 섞여 오지 않게 사업자번호가 같은 항목만 받는다.
        items = [it for it in items if _digits(it.get("bizno")) == lead["사업자번호"]]
        if items:
            _working_div[:] = [div]
            return to_row(lead, items[0], today)
    return None


def fetch_by_name(key, lead, session, today):
    """사업자번호를 모를 때 회사 이름으로 찾는다. 이름이 같은 회사가 딱 하나일 때만 받는다."""
    name = lead.get("원청", "")
    if not name:
        return None
    url = config.CORP_BASE + config.CORP_BASIC_INFO
    for div in config.CORP_INQRY_DIVS:
        params = {
            "serviceKey": key, "inqryDiv": div, "corpNm": name,
            "type": "json", "numOfRows": 20, "pageNo": 1,
        }
        _, items = _items(_get_json(session, url, params, key, retries=2))
        matches = [it for it in items if same_name(it.get("corpNm"), name)]
        if len({_digits(it.get("bizno")) for it in matches}) == 1:
            return to_row(lead, matches[0], today)
        if items:
            return None  # 조회는 됐지만 어느 회사인지 가릴 수 없다
    return None


def fill(key, leads, path, today=None):
    """리드에 기업전화·회사주소·홈페이지를 붙인다. (저장분에서 채운 수, API로 새로 채운 수, API 상태)"""
    today = today or date.today()
    rows = load(path)
    session = requests.Session()
    cached = fetched = 0
    api = "쓰지 않음"
    for lead in leads:
        row = find(rows, lead)
        if row:
            cached += 1
        elif api != "실패":
            try:
                lookup = fetch if lead.get("사업자번호") else fetch_by_name
                row = lookup(key, lead, session, today)
                api = "정상"
            except (RuntimeError, requests.RequestException):
                # 활용신청이 안 됐거나 한도를 넘었다. 남은 회사는 저장분만 쓴다.
                api = "실패"
            if row:
                rows.append(row)
                fetched += 1
            time.sleep(config.PAGE_DELAY)
        if row:
            for col in ("기업전화", "회사주소", "홈페이지"):
                lead[col] = row[col]
    if fetched:
        save(path, rows)
    return cached, fetched, api
