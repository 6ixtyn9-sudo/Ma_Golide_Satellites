"""The ESPN history probe measures the provider's own reader; it never fetches in tests."""
from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from ingestion.models import League  # noqa: E402
from ingestion.http import HttpError  # noqa: E402
from probe_espn_history import _spread, main, parse_seasons, probe, verdict  # noqa: E402

FIXTURES = Path(__file__).parent / "fixtures" / "espn"


def _fixture(name: str) -> dict:
    return json.loads((FIXTURES / name).read_text())


def _index(event_ids):
    return {
        "count": len(event_ids),
        "pageCount": 1,
        "items": [{"$ref": f"https://sports.core.api.espn.com/v2/sports/basketball/leagues/nbl/events/{e}"} for e in event_ids],
    }


def test_probe_counts_reconciling_finals_and_names_the_floor_season():
    calls: list[str] = []

    def fetch(url: str):
        calls.append(url)
        if "leagues/nbl/events?dates=2026" in url:
            # six ids; a spread of three reads positions 0, 2 and 4 — the fillers are never requested
            return _index(["401909936", "7", "401909941", "8", "401909939", "9"])
        if "leagues/nbl/events?dates=2025" in url:
            return _index([])  # the season below answers empty
        if "leagues/nbl/events?dates=2024" in url:
            raise HttpError(500, url)  # a provider failure is reported, not raised
        if "summary?event=401909936" in url:
            return _fixture("summary_401909936.json")
        if "summary?event=401909939" in url:
            return _fixture("summary_401909939_ot.json")
        if "summary?event=401909941" in url:
            return _fixture("summary_401909941_live.json")
        raise AssertionError(url)  # pragma: no cover - defensive route assertion

    receipt = probe(League.AUSTRALIA_NBL, [2026, 2025, 2024], fetch, events=3, delay=0.0)
    season = receipt["seasons"][0]
    assert "leagues/nbl/" in calls[0]  # the league's own core route, not the NBA one
    assert _spread(["a", "b", "c", "d", "e", "f"], 3) == ["a", "c", "e"]
    assert (season["index_count"], season["events_read"], season["final"], season["reconciled"]) == (6, 3, 2, 2)
    assert season["coverage"] == {
        "reconciled_periods": 2,
        "final_score_only": 0,
        "unreconciled_periods": 0,
        "non_final_provider_status": 1,
    }
    assert receipt["seasons"][1]["index_count"] == 0 and receipt["seasons"][1]["events_read"] == 0
    assert receipt["seasons"][2]["notes"] and "HttpError" in receipt["seasons"][2]["notes"][0]
    out = receipt["verdict"]
    assert out == {
        "earliest_season_with_reconciled_final": 2026,
        "first_empty_season_below_it": 2025,
        "seasons_with_finals_but_no_reconciling_quarters": [],
        "seasons_with_index_errors": [2024],
        "suggested_floor": 2026,
        "ready_for_history_floors": True,
    }


def test_finals_without_quarters_are_reported_and_never_counted():
    rows = [
        {"season": 2026, "index_count": 3, "final": 3, "reconciled": 0, "notes": []},
        {"season": 2025, "index_count": 0, "final": 0, "reconciled": 0, "notes": []},
        {"season": 2024, "index_count": 0, "final": 0, "reconciled": 0, "notes": ["index: HttpError: 500"]},
    ]
    out = verdict(rows)
    assert out["ready_for_history_floors"] is False
    assert out["suggested_floor"] is None
    assert out["seasons_with_finals_but_no_reconciling_quarters"] == [2026]
    assert out["first_empty_season_below_it"] is None
    assert out["seasons_with_index_errors"] == [2024]


def test_cli_writes_a_receipt_from_the_injected_fetch(tmp_path, capsys):
    urls: list[str] = []

    def fetch(url: str):
        urls.append(url)
        return _index([])

    code = main(
        ["--league", "NBL", "--seasons", "2026,2025", "--events", "0", "--delay", "0", "--outdir", str(tmp_path / "espn_probe")],
        fetch=fetch,
    )
    assert code == 0
    assert parse_seasons("2026-2023") == [2026, 2025, 2024, 2023] and parse_seasons("2024, 2026") == [2024, 2026]
    receipt = json.loads((tmp_path / "espn_probe" / "australia_nbl_probe_receipt.json").read_text())
    assert receipt["league"] == "AUSTRALIA_NBL" and [row["season"] for row in receipt["seasons"]] == [2026, 2025]
    assert receipt["verdict"]["ready_for_history_floors"] is False
    assert receipt["transport"]["network_requests"] == 2 == len(urls)
    assert "ready for HISTORY_FLOORS = False" in capsys.readouterr().out
