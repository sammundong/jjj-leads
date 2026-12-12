import argparse
import sys


def main():
    parser = argparse.ArgumentParser(prog="leads", description="직직직 영업 리드 엔진")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("probe", help="각 API를 한 번씩 호출해 응답 예시를 저장한다")
    args = parser.parse_args()

    if args.command == "probe":
        from .probe import run

        sys.exit(run())


if __name__ == "__main__":
    main()
