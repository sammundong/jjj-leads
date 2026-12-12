import argparse
import sys


def main():
    parser = argparse.ArgumentParser(prog="leads", description="직직직 영업 리드 엔진")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("probe", help="각 API를 한 번씩 호출해 응답 예시를 저장한다")
    p_run = sub.add_parser("run", help="전국 공사계약을 수집·거르기 해 파일로 저장한다")
    p_run.add_argument(
        "--dry-run",
        action="store_true",
        help="노션을 건드리지 않고 output 파일만 만든다 (현재 기본 동작)",
    )
    p_run.add_argument("--top", type=int, default=None, help="상위 N개만 남긴다 (0=전부)")
    p_run.add_argument("--days", type=int, default=None, help="최근 며칠 계약을 모을지")
    args = parser.parse_args()

    if args.command == "probe":
        from .probe import run

        sys.exit(run())

    if args.command == "run":
        from . import config, run as runner

        sys.exit(
            runner.run(
                dry_run=args.dry_run,
                top=config.TOP_N if args.top is None else args.top,
                days=config.COLLECT_DAYS if args.days is None else args.days,
            )
        )


if __name__ == "__main__":
    main()
