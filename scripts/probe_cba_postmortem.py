"""Post-mortem probe: why official CBA results stopped settling (2026-12-19+).

Symptom (committed operator evidence)
------------------------------------
Every CBA slate from 2026-12-19 onward renders ``lifecycle=RESULT_UNRESOLVABLE``
while slates through 2026-12-18 settled normally. The store's games are FINAL
(status 4 seen on the official day route) but carry no gradeable ``actual``,
so ``cbaleague.attach_result`` -- the only writer of a reconciled CBA final --
has been failing since the first post-game tick of 2026-12-19 (~14:00Z).

What this probe establishes
---------------------------
The settlement path has two data hops, and both must answer:

1. ``GET  /api/schedules/day?auto=0&day=YYYY-MM-DD`` -- day rows (status,
   final scores).  Verified intact on 2026-12-25 for the stuck 2026-12-24
   slate: ``status: 4``, finals 96/109, full row shape.
2. ``POST /api/schedule-quarters/getQuarterInfo`` with a JSON body -- the
   period scores without which no result may be written (the adapter refuses
   final-score-only results by design).

As of the fix for the 2026-12-19 break the adapter asks the quarter route
over ``GET ?scheduleId=`` first (verified live 2026-12-25: the payload for
the stuck game sums to exactly the day row's 96/109 finals) and keeps the
observed POST ``{"scheduleId": <int>}`` as fallback.  What remains
uncaptured is the POST's own failure envelope -- the runner's logs are
unreachable from the workspace, and this sandbox cannot complete a POST to
the host.  This probe records it: the GET day rows, the GET quarter route,
and both POST body shapes (int, as the adapter sends; string, as the
published OpenAPI mirror documents), verbatim with status codes.

Politeness
----------
Bounded (<= 6 requests), paced >= 2.5s apart, read-only, no credentials.
The host publishes no crawl rules for this path; the pace is deliberately
conservative.  This script is never invoked by the pipeline; it runs only
when an operator dispatches it.

Usage
-----
    python scripts/probe_cba_postmortem.py --out cba_probe_result.md
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import requests  # noqa: E402

from ingestion.providers._cba_aes import Undecryptable, decrypt_body  # noqa: E402

BASE_URL = "https://data-server.cbaleague.com/api"
REFERER = "https://www.cbaleague.com/data/"
KEY = b"uVayqL4ONKjFbVzQ"
PACING_SECONDS = 2.5
TIMEOUT = 20.0
#: One stuck slate near the break, one near today, and one scheduleId that
#: every stuck card in localdata/cba references.
DAY_SAMPLES = ("2026-12-18", "2026-12-19", "2026-12-24")
STUCK_SCHEDULE_ID = "100110785"


def _pace() -> None:
    time.sleep(PACING_SECONDS)


def _head(text: str, limit: int = 400) -> str:
    text = text or ""
    return text if len(text) <= limit else text[:limit] + f"... <{len(text)} chars total>"


def _describe_body(raw: str) -> str:
    """What the body IS: decrypted JSON, the API's plain 500 envelope, or neither."""
    try:
        payload = decrypt_body(raw, KEY)
    except Undecryptable as exc:
        return f"NOT DECRYPTABLE ({exc}); raw head: {_head(raw)}"
    return "decrypted: " + _head(json.dumps(payload, ensure_ascii=False), 1200)


def probe_day(day: str) -> dict:
    _pace()
    url = f"{BASE_URL}/schedules/day?auto=0&day={day}"
    record: dict = {"hop": "GET schedules/day", "day": day, "url": url}
    try:
        response = requests.get(
            url, headers={"Referer": REFERER}, timeout=TIMEOUT
        )
    except Exception as exc:  # noqa: BLE001 - the failure text is the evidence
        record["error"] = f"{type(exc).__name__}: {exc}"
        return record
    record["http_status"] = response.status_code
    record["content_type"] = response.headers.get("Content-Type", "")
    record["bytes"] = len(response.content)
    if response.status_code != 200:
        record["body"] = _head(response.text)
        return record
    try:
        rows = decrypt_body(response.text, KEY)
    except Undecryptable as exc:
        record["decrypt"] = f"FAILED: {exc}"
        record["body"] = _head(response.text)
        return record
    record["decrypt"] = "ok"
    record["row_count"] = len(rows) if isinstance(rows, list) else None
    if isinstance(rows, list):
        record["rows"] = [
            {
                "scheduleId": row.get("scheduleId"),
                "status": row.get("status"),
                "status_type": type(row.get("status")).__name__,
                "homeTeamScore": row.get("homeTeamScore"),
                "homeTeamScore_type": type(row.get("homeTeamScore")).__name__,
                "visitingTeamScore": row.get("visitingTeamScore"),
                "visitingTeamScore_type": type(row.get("visitingTeamScore")).__name__,
                "homeTeamName": row.get("homeTeamName"),
                "visitingTeamName": row.get("visitingTeamName"),
                "scheduleTime": row.get("scheduleTime"),
                "keys": sorted(row.keys()),
            }
            for row in rows
            if isinstance(row, dict)
        ]
    return record


def probe_quarter_info_get(schedule_id: str) -> dict:
    """GET the quarter route the adapter now asks first (query form)."""
    _pace()
    url = f"{BASE_URL}/schedule-quarters/getQuarterInfo?scheduleId={schedule_id}"
    record: dict = {"hop": "GET schedule-quarters/getQuarterInfo", "url": url}
    try:
        response = requests.get(url, headers={"Referer": REFERER}, timeout=TIMEOUT)
    except Exception as exc:  # noqa: BLE001 - the failure text is the evidence
        record["error"] = f"{type(exc).__name__}: {exc}"
        return record
    record["http_status"] = response.status_code
    record["bytes"] = len(response.content)
    if response.status_code != 200:
        record["body"] = _head(response.text)
        return record
    record["body_analysis"] = _describe_body(response.text)
    return record


def probe_quarter_info(schedule_id: str, *, as_string: bool) -> dict:
    """POST the exact body the settlement path sends (or its string variant)."""
    _pace()
    body_value: object = schedule_id if as_string else int(schedule_id)
    url = f"{BASE_URL}/schedule-quarters/getQuarterInfo"
    record: dict = {
        "hop": "POST schedule-quarters/getQuarterInfo",
        "body_shape": "string scheduleId" if as_string else "int scheduleId (adapter default)",
        "body": json.dumps({"scheduleId": body_value}),
        "url": url,
    }
    try:
        response = requests.post(
            url,
            data=json.dumps({"scheduleId": body_value}),
            headers={"Referer": REFERER, "Content-Type": "application/json"},
            timeout=TIMEOUT,
        )
    except Exception as exc:  # noqa: BLE001 - the failure text is the evidence
        record["error"] = f"{type(exc).__name__}: {exc}"
        return record
    record["http_status"] = response.status_code
    record["content_type"] = response.headers.get("Content-Type", "")
    record["bytes"] = len(response.content)
    if response.status_code != 200:
        record["body"] = _head(response.text)
        return record
    record["body_analysis"] = _describe_body(response.text)
    return record


def _annotate(record: dict) -> None:
    """Surface one hop's verdict as a Actions annotation (API-readable backup)."""
    import os

    if os.environ.get("GITHUB_ACTIONS") != "true":
        return
    label = record["hop"] + (f" {record.get('day')}" if record.get("day") else "")
    label += f" [{record.get('body_shape')}]" if record.get("body_shape") else ""
    if record.get("error"):
        verdict = f"transport failure: {record['error']}"
    elif record.get("http_status") not in (None, 200):
        verdict = f"HTTP {record['http_status']}: {record.get('body') or record.get('body_analysis') or ''}"
    elif record.get("decrypt") and str(record["decrypt"]).startswith("FAILED"):
        verdict = f"decrypt failed: {record['decrypt']}"
    elif record.get("decrypt") == "ok":
        verdict = f"day rows OK ({record.get('row_count')} rows)"
    else:
        verdict = f"200: {record.get('body_analysis') or ''}"
    print(f"::error title=CBA probe::{label} -> {verdict}")


def render(report: dict) -> str:
    lines = [
        "# CBA results post-mortem probe",
        "",
        f"- generated: {report['generated_utc']}",
        f"- egress: {report['egress_note']}",
        f"- pacing: {PACING_SECONDS}s between {report['request_count']} bounded requests",
        "",
        "## Hops",
        "",
    ]
    for record in report["records"]:
        lines.append(f"### {record['hop']}" + (f" — {record.get('day') or record.get('body_shape')}" if (record.get('day') or record.get('body_shape')) else ""))
        lines.append("")
        lines.append("```json")
        lines.append(json.dumps(record, ensure_ascii=False, indent=2, default=str))
        lines.append("```")
        lines.append("")
    lines.extend(
        [
            "## Reading guide",
            "",
            "- A settlement needs BOTH hops: day rows carrying `status: 4` with final",
            "  scores, and a decryptable `getQuarterInfo` body whose periods reconcile",
            "  against those finals. `cbaleague.attach_result` raises (and the game is",
            "  quarantined, never written) if either hop fails.",
            "- Since the 2026-12-19 break the adapter asks the quarter route over",
            "  `GET ?scheduleId=` first; the POST records below are the fallback",
            "  transport's envelope -- the one piece of evidence still missing.",
            "- An HTTP 500 with a plain JSON envelope on the POST is the API's",
            "  documented \"body the API dislikes\" answer (missing/wrongly typed field).",
            "- A POST error that never decrypts is exactly what the adapter records as",
            "  `actual_result: body did not decrypt` / `HTTP <status>` gaps.",
            "- Since the 2026-12-19 fix the adapter asks the quarter route over",
            "  `GET ?scheduleId=` first; the POST records here capture the fallback",
            "  envelope that the workspace still cannot see.",
        ]
    )
    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", default="cba_probe_result.md")
    args = parser.parse_args()

    records: list[dict] = []
    for day in DAY_SAMPLES:
        records.append(probe_day(day))
    records.append(probe_quarter_info_get(STUCK_SCHEDULE_ID))
    records.append(probe_quarter_info(STUCK_SCHEDULE_ID, as_string=False))
    records.append(probe_quarter_info(STUCK_SCHEDULE_ID, as_string=True))

    report = {
        "generated_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "egress_note": "GitHub Actions runner (the same egress the failing lane uses)",
        "request_count": len(records),
        "records": records,
    }
    text = render(report)
    Path(args.out).write_text(text, encoding="utf-8")
    print(text)
    for record in records:
        _annotate(record)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
