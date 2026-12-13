"""전화 목록: 전체 리드에서 전화할 규모의 공사만 추려 사람이 볼 파일로 만든다."""
import csv

from . import config, select

COLS = ["순위", "원청", "현장명", "규모(억원)", "계약일", "발주기관", "출처"]


def candidates(leads, today):
    """금액 범위 안의 리드를 그 안에서 다시 점수 매겨 돌려준다. 원본은 바꾸지 않는다."""
    in_range = [
        dict(x) for x in leads if config.CALL_MIN_WON <= x["규모"] <= config.CALL_MAX_WON
    ]
    return select.score(in_range, today=today)


def _rows(chosen):
    return [
        [
            i, x["원청"], x["현장명"], f"{x['규모'] / 1e8:.1f}",
            x["날짜"], x["발주기관"], x["출처"],
        ]
        for i, x in enumerate(chosen, 1)
    ]


def _cell(value):
    return " ".join(str(value).split()).replace("|", "\\|")


def to_markdown(chosen, stamp):
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    lines = [
        f"# 전화 목록 {stamp}",
        "",
        f"나라장터 최근 공사계약 중 {low:g}억~{high:g}억 원, {len(chosen)}곳. 한 업체는 한 번만 나온다.",
        "",
        "| " + " | ".join(COLS) + " |",
        "|" + "---|" * len(COLS),
    ]
    for *cells, url in _rows(chosen):
        link = f"[계약 보기](<{url}>)" if url else ""
        lines.append("| " + " | ".join([_cell(c) for c in cells] + [link]) + " |")
    return "\n".join(lines) + "\n"


def write(out_dir, stamp, chosen):
    """GitHub에서 볼 표(md)와 엑셀용 csv를 쓴다."""
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"call_list_{stamp}.md").write_text(
        to_markdown(chosen, stamp), encoding="utf-8"
    )
    with (out_dir / f"call_list_{stamp}.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLS)
        w.writerows(_rows(chosen))
