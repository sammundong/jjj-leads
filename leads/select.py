"""거르기·중복 제거·점수·상위 선별."""
import csv
from datetime import date
from pathlib import Path

from . import config

ROOT = Path(__file__).resolve().parent.parent


def load_exclude(path=None):
    """exclude.csv의 업체명 집합을 돌려준다. 파일이 없으면 빈 집합."""
    path = Path(path) if path else ROOT / "exclude.csv"
    if not path.exists():
        return set()
    names = set()
    with path.open(encoding="utf-8") as f:
        for row in csv.reader(f):
            if row and row[0].strip() and not row[0].startswith("#"):
                names.add(row[0].strip())
    return names


def drop_excluded(leads, exclude):
    return [x for x in leads if x.get("원청", "") not in exclude]


def dedup(leads):
    """통합계약번호, 그다음 (원청, 현장명)으로 중복을 제거한다."""
    seen_no, seen_pair, out = set(), set(), []
    for x in leads:
        no = x.get("untyCntrctNo", "")
        pair = (x.get("원청", ""), x.get("현장명", ""))
        if no and no in seen_no:
            continue
        if pair in seen_pair:
            continue
        if no:
            seen_no.add(no)
        seen_pair.add(pair)
        out.append(x)
    return out


def drop_recent(leads, recent_sites):
    """지난 8주 안에 이미 올린 현장명을 제외한다."""
    recent = set(recent_sites or ())
    return [x for x in leads if x.get("현장명", "") not in recent]


def _recency(day_str, today):
    try:
        y, m, d = int(day_str[:4]), int(day_str[5:7]), int(day_str[8:10])
        age = (today - date(y, m, d)).days
    except (ValueError, TypeError):
        return 0.0
    span = max(config.COLLECT_DAYS - 1, 1)
    return max(0.0, 1.0 - min(age, span) / span)


def score(leads, today=None):
    """규모(정규화)*0.6 + 최근성*0.4 를 각 리드의 '점수'로 넣고 내림차순 정렬."""
    today = today or date.today()
    sizes = [x.get("규모", 0) for x in leads]
    top = max(sizes) if sizes else 0
    for x in leads:
        size_norm = (x.get("규모", 0) / top) if top else 0.0
        rec = _recency(x.get("날짜", ""), today)
        x["점수"] = round(config.W_SIZE * size_norm + config.W_RECENCY * rec, 4)
    return sorted(leads, key=lambda x: x["점수"], reverse=True)


def top_n(leads, n=config.TOP_N):
    return leads if not n else leads[:n]
