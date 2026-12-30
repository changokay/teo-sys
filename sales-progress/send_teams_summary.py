#!/usr/bin/env python3
"""영업부문 진척 요약을 Teams 웹훅(Workflows)으로 보냅니다.

웹훅 주소는 환경 변수 TEAMS_WEBHOOK_URL 에서만 읽습니다. 저장소나 로그에 남기지 마세요.
  python3 sales-progress/send_teams_summary.py --dry-run   # 보내지 않고 내용만 출력
  TEAMS_WEBHOOK_URL=... python3 sales-progress/send_teams_summary.py
"""
import argparse
import csv
import json
import os
import sys
import urllib.error
import urllib.request
from pathlib import Path

SUMMARY_CSV = Path(__file__).with_name("summary.csv")


def eok(v):
    v = float(v)
    a = abs(v)
    return (f"{v:,.0f}" if a >= 100 else f"{v:,.1f}" if a >= 10 else f"{v:,.2f}") + "억"


def signed(v, unit, digits):
    v = float(v)
    return ("+" if v > 0 else "−" if v < 0 else "") + f"{abs(v):,.{digits}f}{unit}"


def rate_line(r):
    return f"- {r['이름']} **{float(r['달성율_pct']):.1f}%** ({eok(r['실적_억'])} / {eok(r['누계목표_억'])})"


def build_blocks(rows):
    dept = next(r for r in rows if r["구분"] == "부문")
    by_rate = lambda level: sorted(
        (r for r in rows if r["구분"] == level and r["달성율_pct"]),
        key=lambda r: -float(r["달성율_pct"]),
    )
    month, day = dept["기준일"].split("-")[1:]
    title = f"영업부문 {int(month)}월 진척 요약 · {int(month)}/{int(day)} 기준"
    total = "\n".join([
        f"- 누계 실적 **{eok(dept['실적_억'])}** / 누계 목표 {eok(dept['누계목표_억'])}"
        f" → 달성율 **{float(dept['달성율_pct']):.1f}%** ({signed(dept['목표차_억'], '억', 2)})",
        f"- 월 목표 {eok(dept['월목표_억'])} 대비 진도율 **{float(dept['진도율_pct']):.1f}%**"
        f" (기대 진도 {float(dept['기대진도율_pct']):.1f}%, {signed(dept['진도차_pp'], '%p', 1)})",
    ])
    sections = [
        ("영업부문 전체", total),
        ("부서(센터)별 달성율", "\n".join(rate_line(r) for r in by_rate("센터"))),
        ("팀별 달성율", "\n".join(rate_line(r) for r in by_rate("팀"))),
    ]
    note = "순매출(VAT 제외). 달성율 = 누계 실적 ÷ 기준일까지의 누계 목표, 진도율 = 누계 실적 ÷ 월 목표"
    return title, sections, note


def build_payload(title, sections, note):
    body = [{"type": "TextBlock", "text": title, "weight": "Bolder", "size": "Medium", "wrap": True}]
    for heading, text in sections:
        body.append({"type": "TextBlock", "text": heading, "weight": "Bolder", "spacing": "Medium", "wrap": True})
        body.append({"type": "TextBlock", "text": text, "spacing": "Small", "wrap": True})
    body.append({"type": "TextBlock", "text": note, "isSubtle": True, "size": "Small", "spacing": "Medium", "wrap": True})
    card = {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type": "AdaptiveCard",
        "version": "1.4",
        "body": body,
    }
    return {
        "type": "message",
        "attachments": [{"contentType": "application/vnd.microsoft.card.adaptive", "content": card}],
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--dry-run", action="store_true", help="보내지 않고 메시지 내용만 출력")
    args = ap.parse_args()

    with open(SUMMARY_CSV, encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    title, sections, note = build_blocks(rows)
    payload = build_payload(title, sections, note)

    if args.dry_run:
        print(title)
        for heading, text in sections:
            print(f"\n■ {heading}\n{text}")
        print(f"\n※ {note}")
        return 0

    url = os.environ.get("TEAMS_WEBHOOK_URL", "").strip()
    if not url.startswith("https://"):
        print("TEAMS_WEBHOOK_URL 이 설정되지 않았습니다.", file=sys.stderr)
        return 2
    req = urllib.request.Request(
        url,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            print(f"Teams 전송 완료 (HTTP {resp.status})")
    except urllib.error.HTTPError as e:  # 주소가 로그에 남지 않도록 상태만 출력
        print(f"Teams 전송 실패 (HTTP {e.code}): {e.read(300).decode('utf-8', 'replace')}", file=sys.stderr)
        return 1
    except urllib.error.URLError as e:
        print(f"Teams 전송 실패: {type(e.reason).__name__}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
