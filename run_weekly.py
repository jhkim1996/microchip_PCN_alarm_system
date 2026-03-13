"""
run_weekly.py
=============
PCN 주간 확인 및 고객 메일 발송 통합 실행 스크립트.

매주 실행하여:
  1. Microchip PCN 사이트에서 이번 주 PCN 자동 수집
  2. 고객 파트번호 엑셀과 매칭
  3. 발송 대상 목록 확인 후 승인 시 Outlook으로 자동 발송

사용법:
    python run_weekly.py                    # 대화형 실행 (기본)
    python run_weekly.py --auto             # 확인 없이 자동 발송
    python run_weekly.py --dry-run          # 미리보기만 (발송 안함)
    python run_weekly.py --display-only     # Outlook 작성창만 띄움
    python run_weekly.py --show-browser     # PCN 조회 브라우저 표시
"""

import argparse
import json
import sys
from datetime import datetime, date, timedelta
from pathlib import Path


# ────────────────────────────────────────────────────
#  설정값
# ────────────────────────────────────────────────────
CONFIG = {
    "EXCEL_PATH": "data/Report_260220_EndCustomer_PartNumber_with_Emails.xlsx",
    "DAYS_BACK": 7,
    "HEADLESS": False,   # True면 PCN 조회 시 브라우저 숨김
    "SENDER_NAME": "infuse",
}
# ────────────────────────────────────────────────────


def print_banner():
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    print()
    print("╔══════════════════════════════════════════════════════════════╗")
    print("║        Microchip PCN 주간 자동 알림 시스템                  ║")
    print(f"║        실행 시각: {now:<43}║")
    print("╚══════════════════════════════════════════════════════════════╝")
    print()


def confirm_send(matched: list[dict], display_only: bool = False) -> bool:
    """발송 전 사용자 확인"""
    action_text = "Outlook 작성창을 엽니다" if display_only else "PCN 안내 메일을 발송합니다"

    print(f"\n{'━'*65}")
    print(f"  📬 아래 {len(matched)}개 업체에 {action_text}.")
    print(f"{'━'*65}")
    for i, m in enumerate(matched, 1):
        pcn_list = " / ".join(p["pcn_number"] for p in m["pcns"])
        parts = " / ".join(p["part_number"] for p in m["pcns"])
        print(f"  {i:2d}. {m['company']:<40s} {m['email']}")
        print(f"       PCN: {pcn_list}  |  Part: {parts}")
    print(f"{'━'*65}")
    print()

    while True:
        ans = input("  진행하시겠습니까? (y=진행 / n=취소 / p=미리보기): ").strip().lower()
        if ans in ("y", "yes"):
            return True
        elif ans in ("n", "no", "q"):
            print("  [취소] 작업을 취소했습니다.")
            return False
        elif ans in ("p", "preview"):
            _print_preview(matched)
        else:
            print("  y, n, p 중 하나를 입력하세요.")


def _print_preview(matched: list[dict]):
    """메일 본문 미리보기"""
    from email_sender import build_subject, build_body

    print()
    for m in matched[:2]:
        subject = build_subject(m["pcns"])
        body = build_body(m["company"], m["pcns"], CONFIG["SENDER_NAME"])
        print(f"{'='*65}")
        print(f"  수신: {m['email']}")
        print(f"  제목: {subject}")
        print(f"{'─'*65}")
        print(body)
        print()

    if len(matched) > 2:
        print(f"  ... 외 {len(matched)-2}건")


def main():
    parser = argparse.ArgumentParser(description="PCN 주간 알림 통합 실행")
    parser.add_argument("--auto", action="store_true", help="확인 없이 자동 발송")
    parser.add_argument("--dry-run", action="store_true", help="미리보기만 (발송 안함)")
    parser.add_argument("--display-only", action="store_true", help="실제 발송하지 않고 Outlook 작성창만 띄움")
    parser.add_argument("--days", type=int, default=CONFIG["DAYS_BACK"], help="최근 N일 검색 (호환용)")
    parser.add_argument("--start-date", default=None, help="검색 시작일 (YYYY-MM-DD)")
    parser.add_argument("--end-date", default=None, help="검색 종료일 (YYYY-MM-DD)")
    parser.add_argument("--excel", default=CONFIG["EXCEL_PATH"])
    parser.add_argument("--send-account", default=None, help="특정 발신 계정 SMTP 주소")
    parser.add_argument("--show-browser", action="store_true", help="PCN 조회 시 브라우저 표시")
    args = parser.parse_args()

    print_banner()

    excel_path = Path(args.excel)
    if not excel_path.exists():
        print(f"[오류] 엑셀 파일을 찾을 수 없습니다: {excel_path}")
        sys.exit(1)

    headless = False if args.show_browser else CONFIG["HEADLESS"]

    from pcn_checker import fetch_recent_pcns, load_customer_parts, match_parts_to_pcns, resolve_date_range

    start_dt, end_dt = resolve_date_range(
        start_date=args.start_date,
        end_date=args.end_date,
        days_back=args.days,
    )

    # ── Step 1: PCN 수집 및 매칭 ──────────────────────────────────────────
    print("▶ Step 1/3  PCN 수집 및 고객 파트 매칭")
    print(f"  엑셀 파일 : {excel_path}")
    print(f"  검색 기간 : {start_dt:%Y-%m-%d} ~ {end_dt:%Y-%m-%d}")
    print(f"  브라우저  : {'숨김' if headless else '표시'}")
    print()

    pcns = fetch_recent_pcns(
        days_back=args.days,
        headless=headless,
        start_date=start_dt,
        end_date=end_dt,
    )
    if not pcns:
        print("[완료] 이번 주 발행된 PCN이 없거나 수집 실패. 종료합니다.")
        sys.exit(0)

    customer_parts = load_customer_parts(str(excel_path))
    matched = match_parts_to_pcns(customer_parts, pcns)

    print(f"\n  → PCN {len(pcns)}건 조회 / 고객 파트 {len(customer_parts)}건 로드 / 매칭 업체 {len(matched)}개")

    # 결과 저장
    Path("pcns.json").write_text(
        json.dumps(pcns, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    Path("matched_results.json").write_text(
        json.dumps(matched, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    if not matched:
        print("\n[완료] 이번 주 PCN과 매칭되는 고객이 없습니다. 종료합니다.")
        sys.exit(0)

    # ── Step 2: 발송 대상 확인 ────────────────────────────────────────────
    print("\n▶ Step 2/3  발송 대상 확인")

    if args.dry_run:
        print("  [DRY RUN 모드] 실제 발송하지 않습니다.")
        _print_preview(matched)
        print("\n[완료] DRY RUN 종료.")
        sys.exit(0)

    if not args.auto:
        should_send = confirm_send(matched, display_only=args.display_only)
        if not should_send:
            sys.exit(0)

    # ── Step 3: Outlook 발송 ─────────────────────────────────────────────
    print("\n▶ Step 3/3  Outlook 작업 시작")

    from email_sender import send_all

    results = send_all(
        matched,
        sender_name=CONFIG["SENDER_NAME"],
        headless=headless,
        dry_run=False,
        display_only=args.display_only,
        send_account_smtp=args.send_account,
    )

    # 결과 저장
    log_path = Path(f"send_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json")
    log_path.write_text(
        json.dumps(results, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    sent = results.get("sent", 0)
    failed = results.get("failed", 0)
    total = results.get("total", len(matched))

    print()
    print("╔══════════════════════════════════════════╗")
    print(f"║  완료: {sent}/{total}건  실패: {failed}건{'':>18}║")
    print(f"║  로그 파일: {str(log_path):<30}║")
    print("╚══════════════════════════════════════════╝")
    print()


if __name__ == "__main__":
    main()