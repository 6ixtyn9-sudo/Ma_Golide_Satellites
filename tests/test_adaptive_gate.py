from __future__ import annotations

from datetime import date, datetime, time, timedelta, timezone
import json
from pathlib import Path
from zoneinfo import ZoneInfo

import pytest

from ingestion.adaptive_gate import (
    GateUncertain,
    HISTORICAL_PENDING_CARD_MAX_AGE_DAYS,
    LEAGUES,
    ScheduleGame,
    TICKET_PUBLICATION_LOCAL_TIME,
    _espn_games,
    _ticket_decision_cutoff,
    evaluate_gate,
    evaluate_league,
    fetch_schedule,
    report_for,
)
from ingestion.league_registry import SPECS

NOW = datetime(2026, 11, 18, 12, 0, tzinfo=timezone.utc)


def _write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload))


def _operator_state(root: Path, config, *, date: str, frozen: str | None = None) -> None:
    state_dir = root / config.state_key
    locks: dict[str, dict] = {}
    if frozen == "ticket":
        locks[date] = {"final": True, "receipt_path": f"auto_tickets_{date}_decision.json"}
        _write_json(
            state_dir / f"auto_tickets_{date}_decision.json",
            {"date": date, "league": config.league, "status": "frozen"},
        )
    elif frozen == "no_bet":
        locks[date] = {
            "final": True,
            "no_bet": True,
            "decision_id": "no-bet",
            "no_bet_decision": {
                "target_date": date,
                "league": config.league,
                "status": "frozen_no_bet",
                "decision_id": "no-bet",
            },
        }
    _write_json(state_dir / "auto_tickets_state.json", {"frozen_by_date": locks})
    _write_json(
        state_dir / "auto_tickets_performance.json",
        {
            "league": config.league_key,
            "pending_positions": 0,
            "pending_accas": 0,
            "pending_singles": 0,
            "awaiting_game_legs": 0,
            "unresolved_result_legs": 0,
            "result_unresolvable_legs": 0,
        },
    )


def _schedule(*games: ScheduleGame):
    def fetch(_config, _date):
        return games

    return fetch


def test_gate_skips_a_valid_idle_league(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")

    before_midday_cutoff = NOW - timedelta(hours=7)  # 07:00 SAST
    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=before_midday_cutoff,
        schedule_fetcher=_schedule(
            ScheduleGame(before_midday_cutoff + timedelta(hours=4), "scheduled"),
        ),
    )

    assert not decision.should_run
    assert decision.reasons == ("no_work",)
    assert decision.scheduled_game_count == 1


def test_gate_wakes_for_legacy_compact_pick_card_report_recovery(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    marker = tmp_path / nba.state_key / "picks_2026-11-17.txt"
    marker.write_text(
        "Ma Golide compact pick lifecycle marker\n"
        "league_state=nba\n"
        "target_date=2026-11-17\n"
        "full_forecast_board=Actions artifact and GitHub Release archive\n"
        "detailed_card_sha256=" + "a" * 64 + "\n"
    )

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert decision.should_run
    assert decision.reasons == ("legacy_compact_pick_card_restore_due",)


def test_gate_wakes_for_prior_pick_and_shadow_cards_with_rendered_pending_grades(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    state_dir = tmp_path / nba.state_key
    (state_dir / "picks_2026-11-17.txt").write_text("grade=PENDING\n")
    (state_dir / "auto_tickets_2026-11-16.txt").write_text("[⏳ PENDING] shadow\n")
    # Descriptive prose and current-date rows must not spur needless recovery.
    (state_dir / "picks_2026-11-15.txt").write_text("latest pending pre-tip observation\n")
    (state_dir / "auto_tickets_2026-11-18.txt").write_text("⏳ PENDING current\n")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert decision.should_run
    assert decision.reasons == (
        "historical_auto_tickets_reconciliation_due:2026-11-16",
        "historical_picks_reconciliation_due:2026-11-17",
    )


def test_gate_publishes_an_identified_fixture_draft_before_its_freeze_window(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    before_midday_cutoff = NOW - timedelta(hours=3)  # 11:00 SAST

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=before_midday_cutoff,
        schedule_fetcher=_schedule(
            ScheduleGame(before_midday_cutoff + timedelta(hours=4), "scheduled", "game-1")
        ),
    )

    assert decision.should_run
    assert decision.reasons == ("pick_draft_publication_due",)


def test_gate_runs_for_an_unfrozen_fixture_freeze_window(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    state_dir = tmp_path / nba.state_key
    (state_dir / "picks_2026-11-18.txt").write_text("dated pick card\n")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW + timedelta(minutes=60), "scheduled", "game-1")),
    )

    assert decision.should_run
    assert decision.reasons == (
        "fixture_pick_freeze_due",
        "ticket_creation_or_acquisition_due",
    )


@pytest.mark.parametrize("league_key", ("NBA", "EUROLEAGUE"))
def test_gate_wakes_at_the_universal_midday_sast_ticket_cutoff(
    tmp_path: Path, league_key: str
):
    league = next(config for config in LEAGUES if config.league_key == league_key)
    _operator_state(tmp_path, league, date="2026-11-18")
    midday_cutoff = datetime(2026, 11, 18, 10, 0, tzinfo=timezone.utc)

    decision = evaluate_league(
        league,
        state_root=tmp_path,
        now=midday_cutoff,
        schedule_fetcher=_schedule(
            ScheduleGame(midday_cutoff + timedelta(hours=13), "scheduled"),
        ),
    )

    assert decision.should_run
    assert decision.reasons == ("ticket_creation_or_acquisition_due",)


@pytest.mark.parametrize("league", LEAGUES)
def test_every_league_uses_the_expected_ticket_cutoff(league):
    tip = datetime(2026, 11, 18, 23, 0, tzinfo=timezone.utc)
    cutoff = _ticket_decision_cutoff(
        league, "2026-11-18", [ScheduleGame(tip, "scheduled")]
    )

    safety_cutoff = tip - timedelta(minutes=120)
    publication_time = league.ticket_publication_local_time
    if publication_time is None:
        # No fixed publication hour: the safety cutoff is the decision point.
        assert cutoff == safety_cutoff
        return
    publication = datetime.combine(
        date(2026, 11, 18), publication_time, tzinfo=ZoneInfo("Africa/Johannesburg")
    ).astimezone(timezone.utc)
    assert cutoff == min(publication, safety_cutoff)
    # Explicit anchors for the two lanes that do not publish at midday.
    if league.league_key == "NCAA_W":
        assert cutoff == datetime(2026, 11, 18, 19, 0, tzinfo=timezone.utc)
    else:
        assert cutoff == datetime(2026, 11, 18, 10, 0, tzinfo=timezone.utc)


def test_nba_g_league_decides_at_the_safety_cutoff_not_at_midday(tmp_path: Path):
    """G League's only book price joins inside the pre-tip window; the 12:00 SAST
    publication locked a no-bet on an unpriced slate (2026-12-05: frozen 10:46Z
    with zero priced candidates, first price joined 19:47Z)."""

    g_league = next(config for config in LEAGUES if config.league_key == "NBA_G_LEAGUE")
    assert g_league.ticket_publication_local_time is None
    _operator_state(tmp_path, g_league, date="2026-11-18")
    midday_cutoff = datetime(2026, 11, 18, 10, 0, tzinfo=timezone.utc)
    evening_tip = datetime(2026, 11, 18, 21, 30, tzinfo=timezone.utc)
    safety_window_open = evening_tip - timedelta(minutes=120)

    # At 12:00 SAST (10:00Z) G League must NOT wake for tickets yet.
    early = evaluate_league(
        g_league,
        state_root=tmp_path,
        now=midday_cutoff,
        schedule_fetcher=_schedule(ScheduleGame(evening_tip, "scheduled")),
    )
    assert "ticket_creation_or_acquisition_due" not in early.reasons

    # One minute before the window opens it still waits ...
    still_waiting = evaluate_league(
        g_league,
        state_root=tmp_path,
        now=safety_window_open - timedelta(minutes=1),
        schedule_fetcher=_schedule(ScheduleGame(evening_tip, "scheduled")),
    )
    assert "ticket_creation_or_acquisition_due" not in still_waiting.reasons

    # ... and at tip - 120m it wakes for the ticket decision.
    due = evaluate_league(
        g_league,
        state_root=tmp_path,
        now=safety_window_open,
        schedule_fetcher=_schedule(ScheduleGame(evening_tip, "scheduled")),
    )
    assert due.reasons == ("ticket_creation_or_acquisition_due",)

    assert _ticket_decision_cutoff(
        g_league, "2026-11-18", [ScheduleGame(evening_tip, "scheduled")]
    ) == datetime(2026, 11, 18, 19, 30, tzinfo=timezone.utc)


def test_registry_is_the_single_source_for_ticket_publication_hours():
    by_key = {config.league_key: config for config in LEAGUES}
    for spec in SPECS:
        assert by_key[spec.league.value].ticket_publication_local_time == (
            spec.ticket_publication_local_time
        )
    assert by_key["NCAA_W"].ticket_publication_local_time == time(hour=21)
    assert by_key["NBA"].ticket_publication_local_time == time(hour=12)
    assert by_key["NBA_G_LEAGUE"].ticket_publication_local_time is None
    assert TICKET_PUBLICATION_LOCAL_TIME == time(hour=12)


def test_ncaa_w_waits_until_2100_sast_for_ticket_window_and_respects_earlier_tip(
    tmp_path: Path,
):
    ncaa_w = next(config for config in LEAGUES if config.league_key == "NCAA_W")
    _operator_state(tmp_path, ncaa_w, date="2026-11-18")
    sixteen_sast_utc = datetime(2026, 11, 18, 14, 0, tzinfo=timezone.utc)
    twenty_one_sast_utc = datetime(2026, 11, 18, 19, 0, tzinfo=timezone.utc)
    evening_tip = datetime(2026, 11, 18, 22, 0, tzinfo=timezone.utc)

    # At 16:00 SAST (09:00 AM ET), NCAA_W must NOT wake for tickets yet.
    early = evaluate_league(
        ncaa_w,
        state_root=tmp_path,
        now=sixteen_sast_utc,
        schedule_fetcher=_schedule(ScheduleGame(evening_tip, "scheduled")),
    )
    assert "ticket_creation_or_acquisition_due" not in early.reasons

    # At 21:00 SAST (14:00 ET), NCAA_W wakes for ticket acquisition.
    due = evaluate_league(
        ncaa_w,
        state_root=tmp_path,
        now=twenty_one_sast_utc,
        schedule_fetcher=_schedule(ScheduleGame(evening_tip, "scheduled")),
    )
    assert due.should_run
    assert due.reasons == ("ticket_creation_or_acquisition_due",)

    # An earlier 20:00 SAST (18:00Z) tip still caps the cutoff at tip - 120m (18:00 SAST / 16:00Z).
    early_cutoff = _ticket_decision_cutoff(
        ncaa_w,
        "2026-11-18",
        [ScheduleGame(datetime(2026, 11, 18, 18, 0, tzinfo=timezone.utc), "scheduled")],
    )
    assert early_cutoff == datetime(2026, 11, 18, 16, 0, tzinfo=timezone.utc)


def test_gate_runs_for_an_unfrozen_slate_inside_the_ticket_window(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(
            ScheduleGame(NOW + timedelta(minutes=60), "scheduled"),
        ),
    )

    assert decision.should_run
    assert decision.reasons == ("ticket_creation_or_acquisition_due",)


def test_gate_accepts_a_valid_frozen_no_bet_for_a_due_game(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18", frozen="no_bet")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW, "live")),
    )

    assert not decision.should_run
    assert decision.reasons == ("no_work",)


def test_gate_fails_open_when_pick_lifecycle_state_is_invalid(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    state_dir = tmp_path / nba.state_key
    (state_dir / "picks_2026-11-18.txt").write_text("dated pick card\n")
    _write_json(
        state_dir / "pick_lifecycle_state.json",
        {"schema_version": "unknown", "league": "NBA", "pending_frozen_games": []},
    )

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW + timedelta(hours=8), "scheduled", "game-later")),
    )

    assert decision.should_run
    assert decision.reasons == ("state_uncertain: pick lifecycle state has an unknown schema",)


def test_gate_rechecks_a_tipped_frozen_pick_until_it_settles(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18", frozen="ticket")
    state_dir = tmp_path / nba.state_key
    (state_dir / "picks_2026-11-18.txt").write_text("dated pick card\n")
    _write_json(
        state_dir / "pick_lifecycle_state.json",
        {
            "schema_version": "magolide.pick_lifecycle_state",
            "league": "NBA",
            "pending_frozen_games": [["game-yesterday", "2026-11-18T11:00:00Z"]],
        },
    )

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW + timedelta(hours=8), "scheduled", "game-later")),
    )

    assert decision.should_run
    assert decision.reasons == ("frozen_pick_settlement_due",)


def test_gate_runs_pending_positions_and_awaiting_results_even_when_the_slate_is_later(
    tmp_path: Path,
):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18", frozen="ticket")
    performance_path = tmp_path / nba.state_key / "auto_tickets_performance.json"
    performance = json.loads(performance_path.read_text())
    performance.update({"pending_positions": 1, "awaiting_game_legs": 3})
    _write_json(performance_path, performance)

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW + timedelta(hours=8), "scheduled")),
    )

    assert decision.should_run
    assert decision.reasons == ("pending_settlement", "result_reconciliation")


def test_gate_fails_open_when_a_schedule_cannot_be_read(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")

    def unavailable(_config, _date):
        raise RuntimeError("temporary provider outage")

    decision = evaluate_league(nba, state_root=tmp_path, now=NOW, schedule_fetcher=unavailable)

    assert decision.should_run
    assert decision.reasons == ("schedule_uncertain: temporary provider outage",)


def test_the_gate_reaches_japan_without_the_requests_package(monkeypatch, tmp_path: Path):
    """The gate runs on a bare interpreter; parsers must not need a transport.

    2026-11-25: both Japan lanes were gated with `schedule_uncertain: No module
    named 'requests'`. Nothing about the timetable was uncertain -- `ingestion.http`
    imported `requests` at module scope, and the gate imports provider modules to
    reach their *parsers* while doing its own reads with urllib. A parser has no
    business requiring a transport, so the import is now guarded and an actual
    fetch asks for the dependency explicitly.
    """

    import subprocess
    import sys

    repo = Path(__file__).resolve().parents[1]
    script = tmp_path / "gate_without_requests.py"
    script.write_text(
        """import sys

sys.modules["requests"] = None  # emulate the gate's bare interpreter

import ingestion.adaptive_gate  # noqa: F401
from ingestion.http import HttpClient
from ingestion.providers import bal, bcl, bleague  # noqa: F401

assert bleague.parse_slate("<ul id='schedule-b1'></ul>") == []

try:
    HttpClient()
except RuntimeError as exc:
    assert "requests" in str(exc)
else:
    raise AssertionError("HttpClient must refuse when requests is unavailable")

print("ok")
"""
    )
    import os

    env = {**os.environ, "PYTHONPATH": str(repo)}
    proc = subprocess.run(
        [sys.executable, str(script)], cwd=repo, capture_output=True, text=True, env=env
    )
    assert proc.returncode == 0, proc.stderr
    assert "ok" in proc.stdout

    # And the probe itself, on the vendored slate capture, with no network.
    from ingestion.adaptive_gate import _bleague_schedule

    japan = next(config for config in LEAGUES if config.league_key == "JAPAN_B_LEAGUE")
    fixture = (
        repo / "tests" / "fixtures" / "bleague" / "captures" / "schedule-2026-10-04-excerpt.html"
    )
    html = fixture.read_text()
    monkeypatch.setattr("ingestion.adaptive_gate._read_limited_response", lambda url: html)

    games = _bleague_schedule(japan, "2026-10-04")

    assert len(games) == 1
    assert games[0].game_id == "BLEAGUE-506418"
    assert games[0].status == "final"
    # 14:05 JST on 2026-10-04 is 05:05 UTC the same day.
    assert games[0].scheduled_utc.strftime("%Y-%m-%dT%H:%M:%SZ") == "2026-10-04T05:05:00Z"


def test_a_settlement_only_tick_is_not_a_full_pipeline_tick(tmp_path: Path):
    """A tick must cost what the lane actually owes.

    On 2026-11-25 all 13 lanes ran the full pipeline -- history replay, forecast,
    freeze, results, tuner -- and ten of them discovered nothing at all, because
    their only due work was settlement or a source that had already failed. The
    matrix now carries a `mode`, and only `full` pays for the replay and tuner.
    """

    from ingestion.adaptive_gate import GateDecision, is_settlement_only_reasons

    nba = LEAGUES[0]
    # Frozen ticket for the date: the lane's decision is recorded, so the only
    # work left is settling the positions that decision opened.
    _operator_state(tmp_path, nba, date="2026-11-18", frozen="ticket")
    performance_path = tmp_path / nba.state_key / "auto_tickets_performance.json"
    performance = json.loads(performance_path.read_text())
    performance.update({"pending_positions": 1, "awaiting_game_legs": 3})
    _write_json(performance_path, performance)

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW + timedelta(hours=8), "scheduled")),
    )

    assert decision.should_run
    assert decision.mode == "settle_only"
    assert decision.matrix_row()["mode"] == "settle_only"
    assert decision.as_dict()["mode"] == "settle_only"

    # Anything that needs fresh forecast, freeze or ticket state (or uncertain/rebased state) is a full tick.
    assert not is_settlement_only_reasons(["fixture_pick_freeze_due"])
    assert not is_settlement_only_reasons(["pick_draft_publication_due"])
    assert not is_settlement_only_reasons(["ticket_creation_or_acquisition_due"])
    assert not is_settlement_only_reasons(["pending_settlement", "fixture_pick_freeze_due"])
    assert not is_settlement_only_reasons(["state_uncertain: missing operator state"])
    # Fail safe on a reason nobody classified: it gets the full pipeline.
    assert not is_settlement_only_reasons(["something_new_we_have_not_classified"])
    assert not is_settlement_only_reasons([])

    # Settlement, reconciliation and retry families are all cheap.
    for reasons in (
        ["pending_settlement", "result_reconciliation"],
        ["historical_auto_tickets_reconciliation_due:2026-11-15"],
        ["frozen_pick_settlement_due"],
        ["schedule_uncertain: no verified date-bounded source"],
        ["environment_error: No module named 'requests'"],
        ["coverage_gap_scan_failed: espn: no events"],
    ):
        assert is_settlement_only_reasons(reasons), reasons

    idle = GateDecision(nba, "2026-11-18", False, ("no_work",), 0)
    assert idle.mode == "idle"


def test_a_skipped_backfill_reports_itself_instead_of_an_empty_history():
    """A settlement-only tick must not look like a lane with no history."""

    from scripts.daily import _skipped_backfill_report

    report = _skipped_backfill_report()["backfill"]
    assert report["status"] == "skipped_settle_only_tick"
    assert report["deep_history"] == {}
    assert report["ledger_dates"] == []
    assert "settlement-only" in report["detail"]


def test_a_missing_module_is_an_environment_error_not_a_schedule_property(tmp_path: Path):
    """2026-11-25: both Japan lanes read `schedule_uncertain: No module named
    'requests'` and went dark. The schedule had nothing to do with it: the gate's
    own runner lacked the dependency, while preflight in the same run installed
    `requests` and passed 1672 tests. A missing import must never be reported as
    timetable evidence -- the lane still fails open, but the label says why.
    """

    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")

    def unavailable(_config, _date):
        raise ModuleNotFoundError("No module named 'requests'")

    decision = evaluate_league(nba, state_root=tmp_path, now=NOW, schedule_fetcher=unavailable)

    assert decision.should_run
    assert decision.reasons == ("environment_error: No module named 'requests'",)
    assert not any("schedule_uncertain" in reason for reason in decision.reasons)


def test_gate_fails_open_when_performance_is_from_the_wrong_league(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    performance_path = tmp_path / nba.state_key / "auto_tickets_performance.json"
    performance = json.loads(performance_path.read_text())
    performance["league"] = "CBA"
    _write_json(performance_path, performance)

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert decision.should_run
    assert decision.reasons == (
        "state_uncertain: operator performance belongs to a different or unknown league",
    )


def test_gate_fails_open_when_a_state_lock_lacks_its_immutable_receipt(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    state_path = tmp_path / nba.state_key / "auto_tickets_state.json"
    _write_json(state_path, {"frozen_by_date": {"2026-11-18": {"final": True}}})

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert decision.should_run
    assert decision.reasons[0].startswith("state_uncertain: missing frozen decision")


def test_fiba_elw_gate_uses_official_competition_schedule_and_canonical_utc(monkeypatch, tmp_path: Path):
    elw = next(config for config in LEAGUES if config.league == "EUROLEAGUE_W")
    _operator_state(tmp_path, elw, date="2026-10-14")
    fixture = json.loads(
        (
            Path(__file__).parent
            / "fixtures"
            / "fiba_euroleague_w"
            / "schedule_209127_20261118.json"
        ).read_text()
    )
    urls: list[str] = []

    def read(url, **_kwargs):
        urls.append(url)
        return fixture

    monkeypatch.setattr("ingestion.adaptive_gate._read_json_response", read)
    games = list(fetch_schedule(elw, "2026-10-14"))

    assert "gdapCompetitionId=209127" in urls[0]
    assert len(games) == 1
    assert games[0].scheduled_utc == datetime(2026, 10, 14, 17, 0, tzinfo=timezone.utc)
    assert games[0].status == "final"


def test_source_unavailable_lane_runs_once_for_a_durable_coverage_gap_then_skips(tmp_path: Path):
    # No active lane is source-unavailable any more: Greece was revived on the
    # fixtures table, and the remaining source-unavailable lanes are retired
    # (decided earlier, so they never reach this branch).  The branch is still
    # part of the contract, so exercise it on a retired contract revived the
    # documented way -- one status flip, nothing else changed.
    from dataclasses import replace

    retired = next(config for config in LEAGUES if config.league_key == "FRANCE_LNB_PRO_A")
    assert retired.status == "retired"
    lnb = replace(retired, status="active", status_detail="")
    _operator_state(tmp_path, lnb, date="2026-11-18")

    def should_not_fetch(_config, _date):
        raise AssertionError("source-unavailable lanes must not fake a schedule fetch")

    first = evaluate_league(lnb, state_root=tmp_path, now=NOW, schedule_fetcher=should_not_fetch)
    assert first.should_run
    assert first.reasons == ("coverage_gap_publication_due",)

    _write_json(
        tmp_path / lnb.state_key / "coverage_gap_2026-11-18.json",
        {
            "schema_version": "magolide.coverage_gap_marker",
            "league": "FRANCE_LNB_PRO_A",
            "target_date": "2026-11-18",
            "schedule_source": "source_unavailable",
        },
    )
    second = evaluate_league(lnb, state_root=tmp_path, now=NOW, schedule_fetcher=should_not_fetch)
    assert not second.should_run
    assert second.reasons == ("no_work",)

    (tmp_path / lnb.state_key / "picks_2026-11-18.txt").write_text("dated pick card\n")
    lifecycle = evaluate_league(lnb, state_root=tmp_path, now=NOW, schedule_fetcher=should_not_fetch)
    assert lifecycle.should_run
    assert lifecycle.reasons == ("source_unavailable_pick_lifecycle_due",)


def test_a_failed_scan_marker_is_retried_and_never_skips_the_lane(tmp_path: Path):
    """A dead source must be reported every tick and retried every tick.

    `source_unavailable` is a static contract: the marker lets the gate stand the
    lane down for the day. `scan_failed` is the opposite -- the source exists and
    failed, and it can recover within the hour -- so the marker is published
    evidence with the provider's own words, and the lane still runs.
    """

    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    _write_json(
        tmp_path / nba.state_key / "coverage_gap_2026-11-18.json",
        {
            "schema_version": "magolide.coverage_gap_marker",
            "league": nba.league_key,
            "target_date": "2026-11-18",
            "schedule_source": nba.schedule_source,
            # The marker's results_source is descriptive; the gate validates
            # schema, league and date.
            "results_source": "espn",
            "status": "scan_failed",
            "detail": "espn: the scoreboard answered 200 with no events for this date",
            "attempted_utc": "2026-11-18T10:00:00Z",
            "scan_rows": 0,
        },
    )

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(ScheduleGame(NOW + timedelta(hours=8), "scheduled")),
    )

    assert decision.should_run
    assert any(
        reason.startswith("coverage_gap_scan_failed:") for reason in decision.reasons
    ), decision.reasons
    assert "no_work" not in decision.reasons


def test_g_league_gate_uses_its_validated_espn_route():
    import ingestion.adaptive_gate as gate

    g_league = next(config for config in LEAGUES if config.league == "NBA_G_LEAGUE")
    assert g_league.schedule_source == "espn"
    assert gate._espn_scoreboard_url(g_league, "2026-11-18") == (
        "https://site.api.espn.com/apis/site/v2/sports/basketball/nba-development/"
        "scoreboard?dates=20261118&limit=100"
    )


def test_empty_espn_date_scoreboard_is_corrobated_before_a_skip(monkeypatch):
    import ingestion.adaptive_gate as gate

    nba = LEAGUES[0]
    calls: list[str] = []
    current_event = {
        "id": "game-on-requested-day",
        "date": "2026-11-18T20:00:00Z",
        "competitions": [
            {
                "date": "2026-11-18T20:00:00Z",
                "status": {"type": {"state": "pre"}},
            }
        ],
    }

    def read(url, **_kwargs):
        calls.append(url)
        return {"events": []} if "dates=20261118" in url else {"events": [current_event]}

    monkeypatch.setattr(gate, "_read_json_response", read)
    with pytest.raises(GateUncertain, match="empty ESPN date-filtered scoreboard conflicts"):
        gate._espn_schedule(nba, "2026-11-18")
    assert len(calls) == 2
    assert "dates=20261118" in calls[0]
    assert "dates=" not in calls[1]


def test_empty_espn_date_scoreboard_can_skip_after_empty_corroboration(monkeypatch):
    import ingestion.adaptive_gate as gate

    nba = LEAGUES[0]
    monkeypatch.setattr(gate, "_read_json_response", lambda *_args, **_kwargs: {"events": []})

    assert gate._espn_schedule(nba, "2026-11-18") == []


def test_euroleague_unbounded_schedule_path_is_explicitly_fail_open(tmp_path: Path):
    euroleague = next(config for config in LEAGUES if config.league == "EuroLeague")
    _operator_state(tmp_path, euroleague, date="2026-11-18")

    def no_date_bounded_source(_config, _date):
        raise RuntimeError("EuroLeague has no verified date-bounded schedule source")

    decision = evaluate_league(
        euroleague,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=no_date_bounded_source,
    )

    assert decision.should_run
    assert decision.reasons == (
        "schedule_uncertain: EuroLeague has no verified date-bounded schedule source",
    )


def test_euroleague_uses_canonical_state_key_while_retaining_cli_alias(tmp_path: Path):
    euroleague = next(config for config in LEAGUES if config.league == "EuroLeague")
    state_dir = tmp_path / euroleague.state_key
    _write_json(state_dir / "auto_tickets_state.json", {"frozen_by_date": {}})
    _write_json(
        state_dir / "auto_tickets_performance.json",
        {
            "league": "EUROLEAGUE",  # exact spelling written by the operator
            "pending_positions": 0,
            "pending_accas": 0,
            "pending_singles": 0,
            "awaiting_game_legs": 0,
            "unresolved_result_legs": 0,
            "result_unresolvable_legs": 0,
        },
    )

    decision = evaluate_league(
        euroleague,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert euroleague.league == "EuroLeague"
    assert euroleague.league_key == "EUROLEAGUE"
    assert not decision.should_run
    assert decision.reasons == ("no_work",)


def test_gate_wakes_when_a_settled_receipt_card_still_advertises_pending(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18", frozen="ticket")
    state_dir = tmp_path / nba.state_key
    performance_path = state_dir / "auto_tickets_performance.json"
    performance = json.loads(performance_path.read_text())
    performance["history"] = [
        {
            "date": "2026-11-18",
            "pending_positions": 0,
            "pending_accas": 0,
            "pending_singles": 0,
            "awaiting_game_legs": 0,
            "unresolved_result_legs": 0,
            "result_unresolvable_legs": 0,
        }
    ]
    _write_json(performance_path, performance)
    (state_dir / "auto_tickets_2026-11-18.txt").write_text("[PAPER] PENDING\n")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert decision.should_run
    assert decision.reasons == ("settlement_view_refresh_due:2026-11-18",)


def test_gate_does_not_wake_a_healed_settlement_view(tmp_path: Path):
    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18", frozen="ticket")
    state_dir = tmp_path / nba.state_key
    performance_path = state_dir / "auto_tickets_performance.json"
    performance = json.loads(performance_path.read_text())
    performance["history"] = [
        {
            "date": "2026-11-18",
            "pending_positions": 0,
            "pending_accas": 0,
            "pending_singles": 0,
            "awaiting_game_legs": 0,
            "unresolved_result_legs": 0,
            "result_unresolvable_legs": 0,
        }
    ]
    _write_json(performance_path, performance)
    (state_dir / "auto_tickets_2026-11-18.txt").write_text("[PAPER] LOSS\n")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )

    assert not decision.should_run
    assert decision.reasons == ("no_work",)


def test_forced_gate_matrix_keeps_all_schedulable_leagues_and_names_the_dark_ones(tmp_path: Path):
    decisions = evaluate_gate(
        state_root=tmp_path,
        now=NOW,
        force_all_reason="manual_read_only_rehearsal",
    )
    report = report_for(decisions, generated_utc=NOW)

    assert report["run_any"] is True
    # Forcing the gate open is a scheduling override, not a revival: dark lanes
    # stay out of the matrix but remain visible in the decisions with a reason.
    assert [row["league"] for row in report["matrix"]["include"]] == [
        config.league for config in LEAGUES if config.status == "active"
    ]
    assert all(row["gate_reason"] == "manual_read_only_rehearsal" for row in report["matrix"]["include"])
    dark = [row for row in report["decisions"] if not row["should_run"]]
    assert {row["league"] for row in dark} == {
        config.league for config in LEAGUES if config.status != "active"
    }
    assert all(row["reasons"][0].startswith("lane_") for row in dark)


def test_gate_bounds_historical_pending_card_recovery_without_weakening_real_settlement(
    tmp_path: Path,
):
    """Legacy pending text cards older than 7 days must not loop hourly forever,
    while cards within 7 days AND real open tickets/frozen picks always wake."""

    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    state_dir = tmp_path / nba.state_key
    assert HISTORICAL_PENDING_CARD_MAX_AGE_DAYS == 7
    # 8 days old -> beyond bounded legacy-card recovery window.
    (state_dir / "picks_2026-11-10.txt").write_text("grade=⏳ PENDING\n")
    (state_dir / "auto_tickets_2026-11-10.txt").write_text("[⏳ PENDING] shadow\n")
    # Exactly 7 days old -> still inside bounded recovery window.
    (state_dir / "picks_2026-11-11.txt").write_text("grade=⏳ PENDING\n")

    decision = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )
    assert decision.should_run
    assert decision.reasons == ("historical_picks_reconciliation_due:2026-11-11",)

    # Removing the 7-day-old card leaves only the 8-day-old legacy residue -> idle.
    (state_dir / "picks_2026-11-11.txt").unlink()
    idle = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )
    assert not idle.should_run
    assert idle.reasons == ("no_work",)

    # A real pending frozen fixture older than 7 days MUST still wake settlement.
    _write_json(
        state_dir / "pick_lifecycle_state.json",
        {
            "schema_version": "magolide.pick_lifecycle_state",
            "league": nba.league,
            "pending_frozen_games": [["old-game-1", "2026-11-05T00:00:00Z"]],
            "dated_reports": {},
            "frozen_by_date": {},
        },
    )
    frozen_wake = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW,
        schedule_fetcher=_schedule(),
    )
    assert frozen_wake.should_run
    assert "frozen_pick_settlement_due" in frozen_wake.reasons


def test_espn_gate_skips_tbd_placeholder_events_and_keeps_real_games():
    payload = {
        "events": [
            {
                "id": "tbd-1",
                "date": "2026-11-18T20:00Z",
                "competitions": [
                    {
                        "date": "2026-11-18T20:00Z",
                        "status": {"type": {"state": "pre"}},
                        "competitors": [
                            {"homeAway": "home", "team": {"id": "-1", "displayName": "TBD"}},
                            {"homeAway": "away", "team": {"id": "-2", "displayName": "TBD"}},
                        ],
                    }
                ],
            },
            {
                "id": "real-1",
                "date": "2026-11-18T22:00Z",
                "competitions": [
                    {
                        "date": "2026-11-18T22:00Z",
                        "status": {"type": {"state": "pre"}},
                        "competitors": [
                            {"homeAway": "home", "team": {"id": "10", "displayName": "Duke Blue Devils"}},
                            {"homeAway": "away", "team": {"id": "20", "displayName": "UConn Huskies"}},
                        ],
                    }
                ],
            },
            {
                "id": "minimal-no-competitors",
                "date": "2026-11-18T23:00Z",
                "competitions": [
                    {
                        "date": "2026-11-18T23:00Z",
                        "status": {"type": {"state": "pre"}},
                    }
                ],
            },
        ]
    }
    games = _espn_games(payload)
    assert [g.game_id for g in games] == ["real-1", "minimal-no-competitors"]


def _espn_payload_event(game_id: str, when: str = "2026-11-18T20:00:00Z") -> dict:
    return {
        "id": game_id,
        "date": when,
        "competitions": [
            {"date": when, "status": {"type": {"state": "pre"}}},
        ],
    }


def test_espn_schedule_retries_a_transient_failure_then_succeeds(monkeypatch):
    import ingestion.adaptive_gate as gate

    nba = LEAGUES[0]
    calls: list[str] = []
    sleeps: list[float] = []

    def read(url, **_kwargs):
        calls.append(url)
        if len(calls) == 1:
            raise GateUncertain("schedule request failed (URLError)")
        return {"events": [_espn_payload_event("retry-game")]}

    monkeypatch.setattr(gate, "_read_json_response", read)
    monkeypatch.setattr(gate, "sleep", sleeps.append)

    games = gate._espn_schedule(nba, "2026-11-18")

    assert [game.game_id for game in games] == ["retry-game"]
    assert len(calls) == 2
    assert sleeps == [0.5]  # one short backoff between attempt 1 and attempt 2


def test_a_transient_transport_blip_never_reaches_the_gate_decision(monkeypatch, tmp_path: Path):
    """One dropped request must not darken the lane the way the 2026-12-08 tick did."""

    import ingestion.adaptive_gate as gate

    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    calls: list[str] = []

    def read(url, **_kwargs):
        calls.append(url)
        if len(calls) == 1:
            raise GateUncertain("schedule request failed (URLError)")
        return {"events": [_espn_payload_event("recovered-game", "2026-11-18T09:00:00Z")]}

    monkeypatch.setattr(gate, "_read_json_response", read)
    monkeypatch.setattr(gate, "sleep", lambda _seconds: None)

    after_blip = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW - timedelta(hours=7),  # same idle shape as the pre-change skip test
        schedule_fetcher=fetch_schedule,
    )

    # The decision is byte-identical to the one a clean read produces: the
    # ladder is invisible on the outcome, only the dark hour is gone.
    clean_calls: list[str] = []

    def clean_read(url, **_kwargs):
        clean_calls.append(url)
        return {"events": [_espn_payload_event("recovered-game", "2026-11-18T09:00:00Z")]}

    monkeypatch.setattr(gate, "_read_json_response", clean_read)
    clean = evaluate_league(
        nba,
        state_root=tmp_path,
        now=NOW - timedelta(hours=7),
        schedule_fetcher=fetch_schedule,
    )

    assert after_blip.as_dict() == clean.as_dict()
    assert after_blip.scheduled_game_count == 1
    assert not any(reason.startswith("schedule_uncertain") for reason in after_blip.reasons)


def test_espn_schedule_reports_exhausted_retries_and_stays_settle_only(monkeypatch, tmp_path: Path):
    import ingestion.adaptive_gate as gate
    from ingestion.adaptive_gate import is_settlement_only_reasons

    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    calls: list[str] = []
    sleeps: list[float] = []

    def read(url, **_kwargs):
        calls.append(url)
        raise GateUncertain("schedule request failed (URLError)")

    monkeypatch.setattr(gate, "_read_json_response", read)
    monkeypatch.setattr(gate, "sleep", sleeps.append)

    with pytest.raises(GateUncertain, match=r"unreachable after 3 attempts \(URLError\)"):
        gate._espn_schedule(nba, "2026-11-18")
    assert [url.split("/")[2] for url in calls] == (
        ["site.api.espn.com"] * 3 + ["site.web.api.espn.com"]
    )
    assert sleeps == [0.5, 1.5]  # bounded, jitter-free backoff
    assert gate.ESPN_GATE_ATTEMPTS == 3
    assert gate.ESPN_GATE_ATTEMPT_TIMEOUT_SECONDS == min(gate.HTTP_TIMEOUT_SECONDS, 10)
    assert gate.ESPN_GATE_RETRY_BACKOFF_SECONDS == (0.5, 1.5)

    decision = evaluate_league(nba, state_root=tmp_path, now=NOW, schedule_fetcher=fetch_schedule)
    assert decision.should_run
    assert decision.reasons[0].startswith(
        "schedule_uncertain: espn nba scoreboard unreachable after 3 attempts (URLError)"
    )
    assert "mirror scoreboard read also failed (URLError)" in decision.reasons[0]
    assert is_settlement_only_reasons(decision.reasons)  # cheap tick, never the full pipeline


def test_espn_ladder_retries_429_and_5xx_but_never_semantic_failures(monkeypatch):
    import ingestion.adaptive_gate as gate
    from urllib.error import HTTPError

    nba = LEAGUES[0]
    calls: list[str] = []
    queued: list = []

    def read(url, **_kwargs):
        calls.append(url)
        item = queued.pop(0)
        if isinstance(item, GateUncertain):
            code = 429 if len(calls) == 1 else 503
            message = "rate limited" if code == 429 else "unavailable"
            raise item from HTTPError(url, code, message, None, None)
        return item

    monkeypatch.setattr(gate, "_read_json_response", read)
    monkeypatch.setattr(gate, "sleep", lambda _seconds: None)
    queued.extend(
        [
            GateUncertain("schedule request failed (HTTPError)"),
            GateUncertain("schedule request failed (HTTPError)"),
            {"events": [_espn_payload_event("throttled-then-ok")]},
        ]
    )
    games = gate._espn_schedule(nba, "2026-11-18")
    assert [game.game_id for game in games] == ["throttled-then-ok"]
    assert len(calls) == 3  # 429 then 503 then success, at the ladder limit

    # A non-JSON body means the endpoint answered: never retried, never mirrored.
    semantic_calls: list[str] = []

    def not_json(url, **_kwargs):
        semantic_calls.append(url)
        raise GateUncertain("schedule response was not JSON")

    monkeypatch.setattr(gate, "_read_json_response", not_json)
    with pytest.raises(GateUncertain, match="was not JSON"):
        gate._espn_schedule(nba, "2026-11-18")
    assert len(semantic_calls) == 1

    # A schema-drifted body fails on the first attempt exactly as before.
    schema_calls: list[str] = []

    def schema_drifted(url, **_kwargs):
        schema_calls.append(url)
        return {"leagues": []}

    monkeypatch.setattr(gate, "_read_json_response", schema_drifted)
    with pytest.raises(GateUncertain, match="lacks an events list"):
        gate._espn_schedule(nba, "2026-11-18")
    assert len(schema_calls) == 1


def test_espn_mirror_route_is_used_only_after_the_primary_exhausts(monkeypatch):
    import ingestion.adaptive_gate as gate

    nba = LEAGUES[0]
    calls: list[str] = []

    def read(url, **_kwargs):
        calls.append(url)
        if url.startswith("https://site.api.espn.com"):
            raise GateUncertain("schedule request failed (URLError)")
        return {"events": [_espn_payload_event("mirror-game")]}

    monkeypatch.setattr(gate, "_read_json_response", read)
    monkeypatch.setattr(gate, "sleep", lambda _seconds: None)

    games = gate._espn_schedule(nba, "2026-11-18")

    assert [game.game_id for game in games] == ["mirror-game"]
    assert [url.split("/")[2] for url in calls] == [
        "site.api.espn.com",
        "site.api.espn.com",
        "site.api.espn.com",
        "site.web.api.espn.com",
    ]

    happy_calls: list[str] = []

    def happy_read(url, **_kwargs):
        happy_calls.append(url)
        return {"events": [_espn_payload_event("primary-game")]}

    monkeypatch.setattr(gate, "_read_json_response", happy_read)
    happy = gate._espn_schedule(nba, "2026-11-18")
    assert [game.game_id for game in happy] == ["primary-game"]
    assert len(happy_calls) == 1 and happy_calls[0].startswith("https://site.api.espn.com")


def test_espn_mirror_zero_events_after_exhaustion_is_uncertain_not_a_skip(
    monkeypatch, tmp_path: Path
):
    """A dead primary plus an empty mirror is uncertainty, never an empty slate."""

    import ingestion.adaptive_gate as gate
    from ingestion.adaptive_gate import is_settlement_only_reasons

    nba = LEAGUES[0]
    _operator_state(tmp_path, nba, date="2026-11-18")
    calls: list[str] = []

    def read(url, **_kwargs):
        calls.append(url)
        if url.startswith("https://site.api.espn.com"):
            raise GateUncertain("schedule request failed (TimeoutError)")
        return {"events": []}

    monkeypatch.setattr(gate, "_read_json_response", read)
    monkeypatch.setattr(gate, "sleep", lambda _seconds: None)

    with pytest.raises(
        GateUncertain,
        match=(
            r"unreachable after 3 attempts \(TimeoutError\);"
            r" mirror scoreboard answered with no events"
        ),
    ):
        gate._espn_schedule(nba, "2026-11-18")
    assert len(calls) == 4

    decision = evaluate_league(nba, state_root=tmp_path, now=NOW, schedule_fetcher=fetch_schedule)
    assert decision.should_run
    assert decision.reasons[0].startswith("schedule_uncertain: espn nba scoreboard unreachable")
    assert "no_work" not in decision.reasons
    assert is_settlement_only_reasons(decision.reasons)


def test_every_espn_league_reads_once_on_a_successful_first_attempt(monkeypatch):
    import ingestion.adaptive_gate as gate

    espn_leagues = [config for config in LEAGUES if config.schedule_source == "espn"]
    assert {config.league for config in espn_leagues} == {
        "NBA",
        "WNBA",
        "NCAA_M",
        "NCAA_W",
        "AUSTRALIA_NBL",
        "NBA_G_LEAGUE",
    }
    seen: list[str] = []

    def happy(url, **_kwargs):
        seen.append(url)
        return {"events": [_espn_payload_event("happy-1")]}

    monkeypatch.setattr(gate, "_read_json_response", happy)

    for config in espn_leagues:
        seen.clear()
        games = gate._espn_schedule(config, "2026-11-18")

        assert [game.game_id for game in games] == ["happy-1"], config.league
        assert len(seen) == 1, config.league  # one bounded read, no mirror, no ladder
        assert seen[0].startswith("https://site.api.espn.com/apis/site/v2/sports/basketball/")
        assert "dates=20261118" in seen[0]


def test_g_league_and_non_espn_lanes_keep_their_successful_first_attempt_decision(
    monkeypatch, tmp_path: Path
):
    import ingestion.adaptive_gate as gate

    g_league = next(config for config in LEAGUES if config.league == "NBA_G_LEAGUE")
    _operator_state(tmp_path, g_league, date="2026-11-18")
    seen: list[str] = []

    def read(url, **_kwargs):
        seen.append(url)
        return {"events": [_espn_payload_event("g-league-game", "2026-11-18T20:00:00Z")]}

    monkeypatch.setattr(gate, "_read_json_response", read)
    decision = evaluate_league(
        g_league, state_root=tmp_path, now=NOW, schedule_fetcher=fetch_schedule
    )

    assert len(seen) == 1  # a successful first attempt stays exactly one bounded read
    assert "basketball/nba-development/" in seen[0]
    assert "dates=20261118" in seen[0]
    assert decision.scheduled_game_count == 1
    assert not any(reason.startswith("schedule_uncertain") for reason in decision.reasons)

    # A non-ESPN source keeps its single read and its exact prior output.
    elw = next(config for config in LEAGUES if config.league == "EUROLEAGUE_W")
    fixture = json.loads(
        (
            Path(__file__).parent
            / "fixtures"
            / "fiba_euroleague_w"
            / "schedule_209127_20261118.json"
        ).read_text()
    )
    fiba_calls: list[str] = []

    def fiba_read(url, **_kwargs):
        fiba_calls.append(url)
        return fixture

    monkeypatch.setattr(gate, "_read_json_response", fiba_read)
    games = list(fetch_schedule(elw, "2026-10-14"))

    assert len(fiba_calls) == 1  # the ladder is ESPN-only; FIBA stays single-attempt
    assert len(games) == 1
    assert games[0].scheduled_utc == datetime(2026, 10, 14, 17, 0, tzinfo=timezone.utc)
    assert games[0].status == "final"


def test_reader_names_the_http_status_it_was_refused_with(monkeypatch):
    """`(HTTPError)` alone hides the only fact that matters: 403 or 503?"""

    import ingestion.adaptive_gate as gate
    from urllib.error import HTTPError, URLError

    def refused(request, timeout=None):
        raise HTTPError(request.full_url, 403, "Forbidden", None, None)

    monkeypatch.setattr(gate, "urlopen", refused)
    with pytest.raises(GateUncertain, match=r"schedule request failed \(HTTPError 403\)"):
        gate._read_limited_response(
            "https://site.api.espn.com/apis/site/v2/sports/basketball/nba/scoreboard?dates=20261209"
        )

    def dropped(request, timeout=None):
        raise URLError("network is unreachable")

    monkeypatch.setattr(gate, "urlopen", dropped)
    with pytest.raises(GateUncertain, match=r"schedule request failed \(URLError\)"):
        gate._read_limited_response(
            "https://site.api.espn.com/apis/site/v2/sports/basketball/nba/scoreboard?dates=20261209"
        )


def test_a_refusing_403_fails_once_while_a_503_is_retried(monkeypatch):
    import ingestion.adaptive_gate as gate

    nba = LEAGUES[0]
    refused: list[str] = []

    def read_403(url, **_kwargs):
        refused.append(url)
        raise GateUncertain("schedule request failed (HTTPError 403)")

    monkeypatch.setattr(gate, "_read_json_response", read_403)
    monkeypatch.setattr(gate, "sleep", lambda _seconds: None)

    with pytest.raises(GateUncertain, match=r"HTTPError 403"):
        gate._espn_schedule(nba, "2026-11-18")
    assert len(refused) == 1  # an endpoint refusing us is not a dropped connection
    assert not any("site.web.api.espn.com" in url for url in refused)

    throttled: list[str] = []

    def read_503(url, **_kwargs):
        throttled.append(url)
        if len(throttled) < 3:
            raise GateUncertain("schedule request failed (HTTPError 503)")
        return {"events": [_espn_payload_event("after-throttle")]}

    monkeypatch.setattr(gate, "_read_json_response", read_503)
    games = gate._espn_schedule(nba, "2026-11-18")
    assert [game.game_id for game in games] == ["after-throttle"]
    assert len(throttled) == 3  # 503 x2 then success, at the ladder limit


def test_decision_lead_is_the_deliberate_tip_minus_120_everywhere():
    """Issue #334: the gate's wake cutoff and the operator's freeze cutoff
    are two constants for one policy. They must agree, and the value is the
    deliberate tip-120 bound -- late-posting lanes keep it (their measured
    pools are negative); changing it is a policy decision, not drift."""
    from forecasting.operator import TICKET_DECISION_LEAD_TIME
    from ingestion.adaptive_gate import DECISION_LEAD_MINUTES

    assert DECISION_LEAD_MINUTES == 120
    assert TICKET_DECISION_LEAD_TIME == timedelta(minutes=DECISION_LEAD_MINUTES)
