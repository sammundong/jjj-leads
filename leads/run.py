"""1단계 수집·거르기 파이프라인. dry-run은 노션을 건드리지 않고 파일만 쓴다."""
import csv
import json
from datetime import datetime, timedelta, timezone
from pathlib import Path

from . import config, select
from .build import build_leads
from .collect import api_key, collect_contracts

KST = timezone(timedelta(hours=9))
ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "output"


def _write(stamp, leads):
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / f"leads_{stamp}.json").write_text(
        json.dumps(leads, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    cols = ["점수", "날짜", "규모", "원청", "현장명", "발주기관", "출처", "untyCntrctNo"]
    with (OUT / f"leads_{stamp}.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for x in leads:
            w.writerow({c: x.get(c, "") for c in cols})


def run(dry_run=True, top=config.TOP_N, days=config.COLLECT_DAYS):
    stamp = datetime.now(KST).strftime("%Y-%m-%d")
    key = api_key()

    items, total = collect_contracts(key, days=days)
    leads = build_leads(items)
    n_raw = len(leads)

    leads = select.drop_excluded(leads, select.load_exclude())
    leads = select.dedup(leads)
    # 노션 연동 전이라 '지난 8주 발행' 목록은 아직 없다(2단계에서 연결).
    leads = select.score(leads)
    leads = select.top_n(leads, top)

    _write(stamp, leads)

    print(f"[{stamp}] 전국 공사계약 total={total}, 수집={n_raw}, 최종={len(leads)}")
    print(f"파일: output/leads_{stamp}.json, output/leads_{stamp}.csv")
    if leads:
        head = leads[0]
        print(f"최고점 예시: {head['점수']} | {head['원청']} | {head['현장명'][:30]} | {head['규모']:,}원")
    if not dry_run:
        print("※ 노션 출력(2단계)은 아직 붙지 않았습니다. 지금은 파일만 생성합니다.")
    return 0
