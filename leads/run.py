"""수집·거르기 파이프라인. dry-run은 노션을 건드리지 않고 파일만 쓴다."""
import csv
import json
from datetime import datetime, timedelta, timezone
from pathlib import Path

from . import calllist, config, notion, select
from .build import build_leads
from .collect import api_key, collect_contracts

KST = timezone(timedelta(hours=9))
ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "output"
CSV_COLS = [
    "점수", "날짜", "규모", "원청", "현장명", "지역", "계약구분", "공종", "착공일",
    "준공일", "수요기관", "발주기관", "계약방법", "출처", "untyCntrctNo",
]


def _write(stamp, leads):
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / f"leads_{stamp}.json").write_text(
        json.dumps(leads, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    with (OUT / f"leads_{stamp}.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CSV_COLS)
        w.writeheader()
        for x in leads:
            w.writerow({c: x.get(c, "") for c in CSV_COLS})


def run(dry_run=True, top=config.TOP_N, days=config.COLLECT_DAYS):
    today = datetime.now(KST).date()
    stamp = today.isoformat()
    key = api_key()
    # 수집에 몇 분 걸리므로 노션 설정이 없으면 시작 전에 멈춘다.
    client = None if dry_run else notion.from_env()

    items, total = collect_contracts(key, days=days)
    leads = build_leads(items)
    n_raw = len(leads)

    leads = [x for x in leads if x["원청"]]
    n_unknown = n_raw - len(leads)
    leads = select.drop_excluded(leads, select.load_exclude())
    leads = select.dedup(leads)
    everything = select.score(leads, today=today)
    to_call = calllist.candidates(everything, today)
    leads = select.top_n(everything, top)

    _write(stamp, leads)

    print(
        f"[{stamp}] 전국 공사계약 total={total}, 수집={n_raw}, "
        f"업체명 없음={n_unknown}, 거른 뒤={len(everything)}, csv·json 저장={len(leads)}"
    )
    print(f"파일: output/leads_{stamp}.json, output/leads_{stamp}.csv")
    if leads:
        head = leads[0]
        print(f"최고점 예시: {head['점수']} | {head['원청']} | {head['현장명'][:30]} | {head['규모']:,}원")
    if client:
        chosen = notion.publish(client, to_call, today)
        print(f"노션: {len(chosen)}곳 추가")
    else:
        # dry-run은 노션을 읽지 않으므로 지난 8주 발행분이 빠지지 않는다.
        chosen = notion.pick(to_call, [], today)
    calllist.write(OUT, stamp, chosen, to_call, everything)
    print(
        f"엑셀: output/call_list_{stamp}.xlsx "
        f"(전화 목록 {len(chosen)}곳, 금액 범위 {len(to_call)}건, 전체 {len(everything)}건)"
    )
    return 0
