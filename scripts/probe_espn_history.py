#!/usr/bin/env python3
"""Probe ESPN's core event index for one lane: does a live season yield finals whose
quarters reconcile, and how far down does the index go?

Why this exists
---------------
A league joins ``espn.HISTORY_FLOORS`` only after its index has been read live:
the route answers, the index enumerates events, summaries parse to a ``Game``
through the provider's own reader, and enough of those Games carry period splits
that add up to the final. The sandbox has no egress, so this is what the
operator runs. It writes nothing to the warehouse: a read body is evidence, a
season that answers nothing is a named failure.

Usage
-----
    python scripts/probe_espn_history.py --league AUSTRALIA_NBL --seasons 2026-2020
    python scripts/probe_espn_history.py --league AUSTRALIA_NBL --seasons 2026 --events 12

Per season: index count and page count, then up to ``--events`` summaries spread
evenly through the index (default 8), each parsed by ``espn.fetch_historical_event``.
The receipt at ``/tmp/espn_probe/<lane>_probe_receipt.json`` records per season
the index count, finals, reconciled finals, the provider's own coverage labels
and error notes, then the verdict: the earliest season with a reconciled final
and the first empty season below it. That pair is what a ``HISTORY_FLOORS``
entry may be set to; a season with finals but no reconciling ones is reported
as such and never counted.

Politeness
----------
One request at a time through the pipeline's own ``HttpClient`` (same user
agent, bounded retries), spaced by ``--delay`` seconds (default 1.0). The season
list and ``--events`` bound the total.
"""
from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Sequence

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ingestion.http import HttpClient  # noqa: E402
from ingestion.identity import now_utc_iso  # noqa: E402
from ingestion.league_registry import parse_league  # noqa: E402
from ingestion.models import Game, GameStatus, League  # noqa: E402
from ingestion.providers import espn  # noqa: E402

DEFAULT_EVENTS = 8
#: Every summary read through ``fetch_historical_event`` lands in one of these.
COVERAGE_LABELS = (
    "reconciled_periods",
    "final_score_only",
    "unreconciled_periods",
    "non_final_provider_status",
)


def _spread(event_ids: Sequence[str], events: int) -> List[str]:
    """Up to ``events`` ids spread evenly through the index, first and last included."""
    if not event_ids or events <= 0:
        return []
    step = max(1, len(event_ids) // events)
    return list(event_ids[::step][:events])


def probe_season(
    league: League, season: int, fetch: Callable[[str], Any], events: int = DEFAULT_EVENTS
) -> Dict[str, Any]:
    """Index one season and read a spread of its summaries. Never raises on provider data."""
    row: Dict[str, Any] = {
        "season": int(season),
        "index_count": 0,
        "index_pages": 0,
        "events_read": 0,
        "final": 0,
        "reconciled": 0,
        "coverage": {label: 0 for label in COVERAGE_LABELS},
        "errors": 0,
        "notes": [],
    }
    try:
        manifest = espn.season_event_index(season, fetch, league)
    except Exception as exc:  # the probe reports, it does not fail
        row["notes"].append(f"index: {type(exc).__name__}: {str(exc)[:160]}")
        return row
    row["index_count"] = int(manifest["count"])
    row["index_pages"] = int(manifest["page_count"])
    for event_id in _spread(manifest["event_ids"], events):
        try:
            game: Game = espn.fetch_historical_event(event_id, fetch, league)
        except Exception as exc:
            row["errors"] += 1
            row["notes"].append(f"{event_id}: {type(exc).__name__}: {str(exc)[:120]}")
            continue
        row["events_read"] += 1
        label = str((game.evidence.get("espn") or {}).get("history", {}).get("coverage") or "unknown")
        row["coverage"][label] = row["coverage"].get(label, 0) + 1
        if game.status is not GameStatus.FINAL:
            continue
        row["final"] += 1
        if game.actual is not None and game.actual.reconciles()[0]:
            row["reconciled"] += 1
    return row


def verdict(rows: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
    """What the per-season rows allow a HISTORY_FLOORS entry to say."""
    reconciled_seasons = [row["season"] for row in rows if row["reconciled"] > 0]
    empty_seasons = [row["season"] for row in rows if row["index_count"] == 0 and not row["notes"]]
    finals_without_quarters = [row["season"] for row in rows if row["final"] > 0 and row["reconciled"] == 0]
    earliest = min(reconciled_seasons) if reconciled_seasons else None
    below = [season for season in empty_seasons if earliest is not None and season < earliest]
    out = {
        "earliest_season_with_reconciled_final": earliest,
        "first_empty_season_below_it": max(below) if below else None,
        "seasons_with_finals_but_no_reconciling_quarters": sorted(finals_without_quarters, reverse=True),
        "seasons_with_index_errors": [row["season"] for row in rows if any(n.startswith("index:") for n in row["notes"])],
        "suggested_floor": earliest,
        "ready_for_history_floors": bool(earliest is not None),
    }
    return out


def probe(
    league: League,
    seasons: Sequence[int],
    fetch: Callable[[str], Any],
    *,
    events: int = DEFAULT_EVENTS,
    delay: float = 1.0,
    sleep: Callable[[float], None] = time.sleep,
) -> Dict[str, Any]:
    rows: List[Dict[str, Any]] = []
    for season in seasons:
        rows.append(probe_season(league, season, fetch, events=events))
        if delay > 0:
            sleep(delay)
    return {
        "schema_version": "magolide.espn.history-probe",
        "league": league.value,
        "generated_utc": now_utc_iso(),
        "events_per_season": int(events),
        "seasons": rows,
        "verdict": verdict(rows),
    }


def parse_seasons(text: str) -> List[int]:
    """``2026-2020`` (descending or ascending) or ``2026,2024`` → ordered list of seasons."""
    out: List[int] = []
    for part in text.split(","):
        part = part.strip()
        if "-" in part:
            lo, hi = sorted(int(value) for value in part.split("-", 1))
            out.extend(range(hi, lo - 1, -1))
        elif part:
            out.append(int(part))
    if not out:
        raise argparse.ArgumentTypeError("no seasons given")
    return out


def _render(receipt: Dict[str, Any]) -> str:
    lines = [
        f"{receipt['league']} · ESPN core index probe · {len(receipt['seasons'])} season(s), "
        f"up to {receipt['events_per_season']} summaries each",
        "season  index  read  final  reconciled  coverage / notes",
    ]
    for row in receipt["seasons"]:
        coverage = " ".join(f"{label}={count}" for label, count in row["coverage"].items() if count)
        notes = (" · ".join(row["notes"]))[:160]
        lines.append(
            f"{row['season']}  {row['index_count']:>5}  {row['events_read']:>4}  {row['final']:>5}  "
            f"{row['reconciled']:>10}  {coverage}{(' · ' + notes) if notes else ''}"
        )
    out = receipt["verdict"]
    lines.append(
        f"verdict: earliest season with a reconciled final = {out['earliest_season_with_reconciled_final']}; "
        f"first empty season below it = {out['first_empty_season_below_it']}; "
        f"ready for HISTORY_FLOORS = {out['ready_for_history_floors']}"
    )
    if out["seasons_with_finals_but_no_reconciling_quarters"]:
        lines.append(
            "seasons with finals but no reconciling quarters: "
            + ", ".join(str(s) for s in out["seasons_with_finals_but_no_reconciling_quarters"])
        )
    return "\n".join(lines)


def main(argv: Sequence[str] | None = None, *, fetch: Callable[[str], Any] | None = None) -> int:
    """Run the probe; ``fetch`` is injectable so tests never touch the network."""
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--league", required=True, help="registry name, e.g. AUSTRALIA_NBL or NBL")
    parser.add_argument("--seasons", required=True, help="e.g. 2026-2020 or 2026,2025")
    parser.add_argument("--events", type=int, default=DEFAULT_EVENTS, help="summaries per season")
    parser.add_argument("--delay", type=float, default=1.0, help="seconds between requests")
    parser.add_argument("--timeout", type=float, default=30.0)
    parser.add_argument("--retries", type=int, default=2)
    parser.add_argument("--outdir", default="/tmp/espn_probe", help="where the receipt is written")
    args = parser.parse_args(argv)

    league = parse_league(args.league)
    seasons = parse_seasons(args.seasons)
    client = HttpClient(timeout=args.timeout, retries=args.retries)
    calls = {"network": 0}

    def counted(url: str) -> Any:
        calls["network"] += 1
        return (fetch or client.get_json)(url)

    receipt = probe(league, seasons, counted, events=args.events, delay=max(0.0, args.delay))
    receipt["transport"] = {"user_agent": client.user_agent, "network_requests": calls["network"]}
    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    path = outdir / f"{league.value.lower()}_probe_receipt.json"
    path.write_text(json.dumps(receipt, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    print(_render(receipt))
    print(f"receipt: {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
