"""수집·거르기 파이프라인. dry-run은 노션을 건드리지 않고 파일만 쓴다."""
import csv
import json
from datetime import datetime, timedelta, timezone
from pathlib import Path

from . import calllist, config, corp, labor, notion, postable, select, site
from .build import build_leads
from .collect import api_key, collect_contracts

KST = timezone(timedelta(hours=9))
ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "output"
CSV_COLS = [
    "점수", "날짜", "규모", "원청", "사업자번호", "현장명", "지역", "현장지역", "계약구분", "공종", "업종",
    "착공일", "준공일", "공사일수", "연인원", "하루인원", "직종",
    "수요기관", "발주기관", "계약방법", "출처", "untyCntrctNo",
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
    everything = select.score(labor.add_estimates(leads), today=today)
    in_range = calllist.candidates(everything, today)

    # 현장지역·업종은 계약 1건씩 조회해야 해서 postable.lookup_order가 정한 순서로 SITE_INFO_MAX건만 묻는다.
    asked_leads = postable.lookup_order(in_range, today)[:config.SITE_INFO_MAX]
    asked, filled = site.add_site_info(key, asked_leads)
    by_number = {x["untyCntrctNo"]: x for x in everything}
    for x in asked_leads:
        if x.get("현장지역") or x.get("업종"):
            x.update(labor.estimate(x))  # 업종을 알았으니 직종을 다시 짐작한다
            same = by_number.get(x["untyCntrctNo"])
            if same is not None:
                same.update({k: x[k] for k in ("현장지역", "업종", "직종")})
    print(f"현장지역·업종 조회 {asked}건 중 {filled}건 채움")
    to_call = postable.keep(in_range, today)
    print(
        f"공고를 올릴 수 있는 현장: 금액 범위 {len(in_range)}건 중 {len(to_call)}건 "
        f"({calllist.scope_name()}, 준공 전)"
    )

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
        published = notion.publish(client, to_call, today)
        print(f"노션: {len(published)}곳 추가")
    # 엑셀을 최대한 경남 업체로 채운다(2026-12-26 사용자 결정).
    # 회사 주소가 있어야 지역을 알 수 있으므로, 공고를 올릴 수 있는 현장 중 CORP_LOOKUP_MAX곳까지 회사 주소를 확인하고
    # 지역 순서(경남 → 부산 → …)로 세운 뒤 앞에서부터 SHEET_MAX줄을 싣는다.
    pool = calllist.lookup_first(to_call)[:config.CORP_LOOKUP_MAX]
    cached, fetched, api = corp.fill(key, pool, ROOT / "corp_phones.csv", today)
    ordered = calllist.region_first(pool)
    # 새로 앞에 온 현장 가운데 현장지역·업종을 아직 묻지 않은 것을 묻는다(많아야 SHEET_MAX건).
    asked_numbers = {x["untyCntrctNo"] for x in asked_leads}
    more = [x for x in ordered[:config.SHEET_MAX] if x["untyCntrctNo"] not in asked_numbers]
    if more:
        asked, filled = site.add_site_info(key, more)
        for x in more:
            if x.get("현장지역") or x.get("업종"):
                x.update(labor.estimate(x))
                same = by_number.get(x["untyCntrctNo"])
                if same is not None:
                    same.update({k: x[k] for k in ("현장지역", "업종", "직종")})
        print(f"앞에 온 현장의 현장지역·업종 조회 {asked}건 중 {filled}건 채움")
    # 업종을 알고 보니 인력이 안 드는 계약이면 뺀다.
    chosen = [x for x in ordered if postable.needs_labor(x)][:config.SHEET_MAX]
    home = sum(1 for x in chosen if calllist.shown(x)["회사 지역"] == calllist.HOME)
    print(
        f"회사 주소 확인 {len(pool)}곳(공고를 올릴 수 있는 현장 {len(to_call)}곳 중). "
        f"엑셀 줄 순서: {calllist.REGION_FIRST_NAME}. 회사가 {calllist.HOME}인 현장 {home}곳이 맨 앞에 있다"
    )
    with_phone = sum(1 for x in chosen if x.get("기업전화"))
    print(
        f"기업 전화번호: {len(chosen)}곳 중 {with_phone}곳 "
        f"(저장분 {cached}, API 신규 {fetched}, 조달업체 API {api})"
    )
    # 엑셀을 만들 때 현장 이미지도 함께 넣는다. 그림을 못 만들어도 엑셀은 만들어진다.
    images = calllist.write(OUT, stamp, chosen, everything)
    print(
        f"엑셀: output/call_list_{stamp}.xlsx "
        f"(현장 목록 {len(chosen)}곳, 전체 {len(everything)}건)"
    )
    print(
        f"현장 이미지: {images['그림 줄']}줄에 그림, output/images_{stamp}.zip에 {images['이미지']}장"
    )
    return 0
