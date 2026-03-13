"""
email_sender.py
===============
matched_results.json을 읽어서 Outlook 데스크톱 앱(COM)으로
각 고객사 담당자에게 PCN 안내 메일을 자동 발송합니다.

전제 조건:
- Windows
- 클래식 Outlook 데스크톱 앱 설치 및 프로필 설정 완료
- 새 Outlook(New Outlook) 말고 클래식 Outlook이어야 함
"""

import argparse
import json
import logging
import time
from datetime import datetime
from pathlib import Path

import pythoncom
import win32com.client


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


def build_subject(pcns: list[dict]) -> str:
    if len(pcns) == 1:
        p = pcns[0]
        part = p["part_number"]
        pcn_num = p["pcn_number"]
        desc_short = p["description"][:30].rstrip()
        return f"[PCN 안내] {part} - {desc_short} ({pcn_num})"

    pcn_nums = ", ".join(p["pcn_number"] for p in pcns[:3])
    if len(pcns) > 3:
        pcn_nums += " 외"
    return f"[PCN 안내] {len(pcns)}건 Product Change Notification ({pcn_nums})"


def build_body(company: str, pcns: list[dict], sender_name: str = "infuse") -> str:
    lines = []
    lines.append(f"안녕하세요, {company} 담당자님.")
    lines.append("")
    lines.append("Microchip Technology의 Product Change Notification(PCN) 발행 내용을 아래와 같이 안내드립니다.")
    lines.append("")

    for i, p in enumerate(pcns, 1):
        if len(pcns) > 1:
            lines.append(f"{'─'*55}")
            lines.append(f"■ PCN #{i}")

        lines.append(f"{'─'*55}")
        lines.append("■ PCN 정보")
        lines.append(f"{'─'*55}")
        lines.append(f"PCN 번호   : {p['pcn_number']}")
        lines.append(f"발행일     : {p['date']}")
        lines.append(f"변경 유형  : {p['pcn_type']}")
        lines.append(f"영향 파트  : {p['part_number']}")
        lines.append("")
        lines.append("■ 변경 내용 요약")
        lines.append(p["description"])
        lines.append("")
        lines.append("※ 해당 변경은 제품의 전기적 특성 및 기능(Form, Fit, Function)에는")
        lines.append("  영향을 주지 않을 수 있으나, 상세 내용을 반드시 확인하시기 바랍니다.")
        lines.append(f"※ 상세 내용: {p.get('pcn_url', 'https://www.microchip.com/product-change-notifications/#/')}")
        lines.append("")

    lines.append(f"{'─'*55}")
    lines.append("")
    lines.append("■ 조치 사항")
    lines.append("- 영향받는 파트를 사용 중이신 경우 PCN 내용을 검토하시기 바랍니다.")
    lines.append("- 문의 사항이 있으시면 담당 영업 담당자에게 연락 주시기 바랍니다.")
    lines.append("")
    lines.append(f"{'─'*55}")
    lines.append("")
    lines.append("궁금한 사항이 있으시면 언제든지 문의해 주세요.")
    lines.append("감사합니다.")
    lines.append("")
    lines.append(f"{sender_name} 드림")

    return "\n".join(lines)


# 기존 pcn_gui.py 호환용 alias
def build_pcn_email_body(company: str, pcns: list[dict], sender_name: str = "infuse") -> str:
    return build_body(company, pcns, sender_name)


def _normalize_recipients(value):
    """
    문자열/리스트/튜플 모두 허용.
    Outlook COM은 여러 주소를 세미콜론(;)으로 구분해서 넣으면 됨.
    """
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, (list, tuple, set)):
        return "; ".join(str(x).strip() for x in value if str(x).strip())
    return str(value).strip()


def _get_outlook_application():
    """
    실행 중인 Outlook에 연결하거나 새로 시작.
    """
    pythoncom.CoInitialize()

    try:
        app = win32com.client.GetActiveObject("Outlook.Application")
        log.info("실행 중인 Outlook에 연결했습니다.")
        return app
    except Exception:
        pass

    try:
        app = win32com.client.Dispatch("Outlook.Application")
        log.info("Outlook.Application을 새로 시작했습니다.")
        return app
    except Exception as e:
        raise RuntimeError(
            "Outlook 데스크톱 앱을 열 수 없습니다. "
            "클래식 Outlook이 설치되어 있고 메일 프로필이 설정되어 있는지 확인하세요."
        ) from e


def _choose_send_account(outlook_app, send_account_smtp: str | None = None):
    """
    특정 발신 계정을 지정하고 싶을 때 사용.
    지정이 없으면 Outlook 기본 계정 사용.
    """
    if not send_account_smtp:
        return None

    target = send_account_smtp.strip().lower()
    session = outlook_app.Session

    for account in session.Accounts:
        try:
            smtp = str(account.SmtpAddress).strip().lower()
            if smtp == target:
                log.info(f"발신 계정 선택: {account.SmtpAddress}")
                return account
        except Exception:
            continue

    raise RuntimeError(f"Outlook 프로필에서 발신 계정 '{send_account_smtp}' 을 찾지 못했습니다.")


def send_via_outlook_com(
    outlook_app,
    to_email: str,
    subject: str,
    body: str,
    cc=None,
    bcc=None,
    attachments=None,
    display_only: bool = False,
    send_account_smtp: str | None = None,
) -> bool:
    """
    Outlook COM으로 메일 발송
    """
    try:
        mail = outlook_app.CreateItem(0)  # olMailItem = 0

        mail.To = _normalize_recipients(to_email)
        cc_value = _normalize_recipients(cc)
        bcc_value = _normalize_recipients(bcc)

        if cc_value:
            mail.CC = cc_value
        if bcc_value:
            mail.BCC = bcc_value

        mail.Subject = subject
        mail.Body = body

        # 발신 계정 지정
        selected_account = _choose_send_account(outlook_app, send_account_smtp)
        if selected_account is not None:
            mail.SendUsingAccount = selected_account

        # 첨부파일
        if attachments:
            for path in attachments:
                p = Path(path)
                if p.exists():
                    mail.Attachments.Add(str(p))
                else:
                    log.warning(f"첨부파일 없음: {p}")

        if display_only:
            mail.Display()
            log.info(f"  📝 작성창만 표시: {to_email}")
        else:
            mail.Send()
            log.info(f"  ✅ 발송 완료: {to_email}")

        return True

    except Exception as e:
        log.error(f"  ❌ 발송 실패: {to_email} / {e}")
        return False


# 기존 함수명 호환용
def send_via_outlook(
    to_email: str,
    subject: str,
    body: str,
    headless: bool = False,
    driver=None,
    outlook_app=None,
    display_only: bool = False,
    send_account_smtp: str | None = None,
) -> bool:
    if outlook_app is None:
        raise ValueError("outlook_app이 필요합니다.")
    return send_via_outlook_com(
        outlook_app=outlook_app,
        to_email=to_email,
        subject=subject,
        body=body,
        display_only=display_only,
        send_account_smtp=send_account_smtp,
    )


# 기존 함수명 호환용
def send_via_gmail(
    to_email: str,
    subject: str,
    body: str,
    headless: bool = False,
    driver=None,
    outlook_app=None,
    display_only: bool = False,
    send_account_smtp: str | None = None,
) -> bool:
    return send_via_outlook(
        to_email=to_email,
        subject=subject,
        body=body,
        headless=headless,
        driver=driver,
        outlook_app=outlook_app,
        display_only=display_only,
        send_account_smtp=send_account_smtp,
    )


def send_all(
    matched: list[dict],
    sender_name: str = "infuse",
    headless: bool = False,
    dry_run: bool = False,
    display_only: bool = False,
    send_account_smtp: str | None = None,
) -> dict:
    """
    matched 목록의 모든 고객에게 메일을 발송합니다.
    dry_run=True이면 실제 발송하지 않고 미리보기만 출력합니다.
    display_only=True이면 메일을 열기만 하고 보내지는 않습니다.
    """
    results = {"date": datetime.now().strftime("%Y-%m-%d"), "results": []}

    print(f"\n{'='*65}")
    print(f"  📬 발송 대상 목록 ({len(matched)}건)")
    print(f"{'='*65}")
    for i, m in enumerate(matched, 1):
        subject = build_subject(m["pcns"])
        pcn_list = ", ".join(p["pcn_number"] for p in m["pcns"])
        print(f"  {i:2d}. 수신: {m['email']}")
        print(f"      업체: {m['company']}")
        print(f"      제목: {subject}")
        print(f"      PCN : {pcn_list}")
        print()

    if dry_run:
        print("[DRY RUN] 실제 발송하지 않습니다.")
        return results

    sent = 0
    failed = 0

    outlook_app = _get_outlook_application()

    for m in matched:
        subject = build_subject(m["pcns"])
        body = build_body(m["company"], m["pcns"], sender_name)
        log.info(f"발송 중: {m['company']} → {m['email']}")

        ok = send_via_outlook_com(
            outlook_app=outlook_app,
            to_email=m["email"],
            subject=subject,
            body=body,
            display_only=display_only,
            send_account_smtp=send_account_smtp,
        )

        status = "sent" if ok else "failed"
        if ok:
            sent += 1
        else:
            failed += 1

        results["results"].append({
            "company": m["company"],
            "email": m["email"],
            "status": status,
        })

        time.sleep(1)

    results["total"] = len(matched)
    results["sent"] = sent
    results["failed"] = failed

    print(f"\n[완료] 전체 {len(matched)}건 중 {sent}건 발송, {failed}건 실패")
    return results


def main():
    parser = argparse.ArgumentParser(description="Outlook 데스크톱(COM) PCN 안내 메일 자동 발송")
    parser.add_argument("--input", default="matched_results.json")
    parser.add_argument("--sender-name", default="infuse")
    parser.add_argument("--headless", action="store_true")  # 기존 호환용, 실제 사용 안 함
    parser.add_argument("--dry-run", action="store_true", default=False)
    parser.add_argument(
        "--display-only",
        action="store_true",
        default=False,
        help="실제 발송하지 않고 Outlook 작성창만 띄웁니다.",
    )
    parser.add_argument(
        "--send-account",
        default=None,
        help="특정 발신 계정 SMTP 주소. 예: jhkim@infuse.co.kr",
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"[오류] {input_path} 파일이 없습니다. 먼저 pcn_checker.py를 실행하세요.")
        return

    matched = json.loads(input_path.read_text(encoding="utf-8"))
    if not matched:
        print("[완료] 발송 대상이 없습니다.")
        return

    results = send_all(
        matched,
        sender_name=args.sender_name,
        headless=args.headless,
        dry_run=args.dry_run,
        display_only=args.display_only,
        send_account_smtp=args.send_account,
    )

    if not args.dry_run:
        log_path = Path(f"send_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json")
        log_path.write_text(
            json.dumps(results, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        print(f"[저장] 발송 로그: {log_path}")


if __name__ == "__main__":
    main()