"""Israel Premier League (Winner League) lane: referenced JSON route, fixture-tested.

Route and field contract referenced from the league site and SportsDataverse
``hoopR`` documentation. Ma Golide retains no first-party response, so the
committed fixture is *shaped* from the documented contract rather than being a
recorded body.

The provider serves local wall-clock time with **no UTC offset**, so the
adapter applies ``Asia/Jerusalem`` explicitly and records the assumption on
every game. Cases covered: a clean regulation final, an overtime final whose
extra periods are exposed, an overtime row whose period points are absent (must
refuse), a short quarter string (must refuse), duplicate team identity (must
refuse), and the DST edge flag.
"""

from __future__ import annotations

import json
from datetime import datetime
from typing import Any, Callable

from ingestion.models import GameStatus, League
from ingestion.pipeline import Pipeline, PipelineConfig
from ingestion.providers import israel_ibl
from ingestion.store import InMemoryStore

FIXTURES = "tests/fixtures/"


def _fixture_json(relative: str) -> Any:
    with open(FIXTURES + relative, encoding="utf-8") as handle:
        return json.loads(handle.read())


def _board_fetch(payload: Any | None = None) -> Callable[[str], Any]:
    body = payload if payload is not None else _fixture_json("israel_ibl/board_2027.json")

    def fetch(url: str) -> Any:
        if "ws.asmx/Games" not in url:
            raise AssertionError(f"unexpected URL: {url}")
        return body

    return fetch


def test_board_url_carries_the_documented_parameters():
    url = israel_ibl.games_url(2027)
    assert "cYear=2027" in url
    assert "board_id=5" in url
    assert "board_round=0" in url and "team_id=0" in url and "team_uid=0" in url
    assert url.startswith("https://basket.co.il/ws/ws.asmx/Games?")
    for bad in (1999,):
        try:
            israel_ibl.games_url(bad)
        except ValueError:
            continue
        raise AssertionError("season below the floor must be refused")


def test_season_end_year_uses_the_provider_convention():
    assert israel_ibl.season_end_year(datetime(2026, 11, 22)) == 2027
    assert israel_ibl.season_end_year(datetime(2027, 5, 1)) == 2027


def test_wall_clock_is_converted_with_the_documented_assumption():
    iso, ambiguous = israel_ibl._tip_utc("22/11/2026", "20:15")
    assert iso == "2026-11-22T18:15:00Z"  # IST is UTC+2 outside DST
    assert ambiguous is False
    summer, _ = israel_ibl._tip_utc("05/07/2026", "20:15")
    assert summer == "2026-07-05T17:15:00Z"  # IDT is UTC+3


def test_regulation_final_reconciles_and_records_the_assumption():
    games = israel_ibl.discover_games("2026-11-22", _board_fetch(), 2027)
    by_id = {game.game_id: game for game in games}
    assert set(by_id) == {"IBL-700001", "IBL-700002"}
    clean = by_id["IBL-700001"]
    assert clean.league is League.ISRAEL_PREMIER_LEAGUE
    # Names pass through the shared canonicaliser, which folds sponsor aliases.
    from ingestion.identity import canonical_team_name

    assert clean.home_name == canonical_team_name("Maccabi Tel Aviv")
    assert clean.away_name == canonical_team_name("Hapoel Jerusalem")
    assert clean.status is GameStatus.FINAL
    assert clean.provider_ids["israel_assumed_timezone"] == "Asia/Jerusalem"
    assert clean.evidence["tip_timezone_assumed"] == "Asia/Jerusalem"
    assert clean.actual is not None
    assert clean.actual.home_quarters == [22.0, 20.0, 24.0, 22.0]
    ok, reason = clean.actual.reconciles()
    assert ok, reason


def test_overtime_periods_are_summed_and_reconcile():
    games = israel_ibl.discover_games("2026-11-22", _board_fetch(), 2027)
    ot = {game.game_id: game for game in games}["IBL-700002"]
    actual = ot.actual
    assert actual is not None
    assert actual.overtime_periods == 1
    assert (actual.home_overtime, actual.away_overtime) == (10.0, 8.0)
    ok, reason = actual.reconciles()
    assert ok, reason


def test_overtime_without_period_points_is_refused():
    failures: list = []
    results = israel_ibl.season_results(2027, _board_fetch(), failures)
    assert {game.game_id for game in results} == {"IBL-700001", "IBL-700002"}
    reasons = {row["game_id"]: row["error"] for row in failures}
    assert "overtime is unavailable" in reasons["700003"]
    assert "fewer than four quarters" in reasons["700004"]
    assert "same team" in reasons["700005"]


def test_short_quarter_string_never_becomes_a_result():
    payload = _fixture_json("israel_ibl/board_2027.json")
    for row in payload["games"]:
        if row["game_id"] == 700002:
            row["score_by_q_1"] = "20|18"
    games = israel_ibl.discover_games("2026-11-22", _board_fetch(payload), 2027)
    assert {game.game_id for game in games} == {"IBL-700001"}
    assert any("fewer than four quarters" in gap["detail"] for gap in israel_ibl.last_gaps())


def test_empty_board_is_refused_rather_than_a_scoreless_season():
    try:
        israel_ibl.fetch_board(2027, _board_fetch({"games": []}))
    except ValueError as exc:
        assert "no games" in str(exc)
    else:
        raise AssertionError("an empty board must be refused")


def test_fetch_game_result_refreshes_from_the_board_and_checks_identity():
    game = israel_ibl.discover_games("2026-11-22", _board_fetch(), 2027)[0]
    refreshed = israel_ibl.fetch_game_result(game, _board_fetch())
    assert refreshed.game_id == game.game_id
    payload = _fixture_json("israel_ibl/board_2027.json")
    payload["games"][0]["team1_name_eng"] = "Some Other Club"
    try:
        israel_ibl.fetch_game_result(game, _board_fetch(payload))
    except Exception:
        pass
    else:
        raise AssertionError("a renamed team must refuse the refresh")


def test_smoke_reports_counts_without_raising():
    report = israel_ibl.smoke(_board_fetch(), 2027)
    assert report["games_found"] == 5
    assert report["results_reconciled"]["complete"] == 2
    assert report["assumed_timezone"] == "Asia/Jerusalem"

    def broken(_url: str):
        raise RuntimeError("boom")

    failed = israel_ibl.smoke(broken, 2027)
    assert failed["status"] == "provider_error"


def test_pipeline_israel_lane_discovers_and_settles_a_date():
    store = InMemoryStore()
    pipeline = Pipeline(
        PipelineConfig(league="ISRAEL_PREMIER_LEAGUE", date_yyyymmdd="20261122"),
        store,
        fetch=_board_fetch(),
        allow_writes=False,
    )
    games = pipeline._discover_games()
    assert {game.game_id for game in games} == {"IBL-700001", "IBL-700002"}
    finals = pipeline._israel_ibl_finals(games)
    assert {game.game_id for game in finals} == {"IBL-700001", "IBL-700002"}
    assert all(game.actual is not None for game in finals)


def test_israel_registry_contract_declares_the_fallback_price_lane():
    from ingestion.league_registry import league_spec

    spec = league_spec(League.ISRAEL_PREMIER_LEAGUE)
    assert spec.schedule_source == "israel_ibl"
    assert spec.results_source == "israel_ibl"
    assert spec.automated_schedule_supported is True
    # The direct comparison page remains the named-book fallback; the
    # competition's own fixtures page now also feeds aggregate, research-only
    # observations (verified 2026-11-23). Neither is a cleared API lane.
    assert spec.book_providers == ("betexplorer", "betexplorer_direct")


# --- captured rows (2026-11-22 probe of basket.co.il board 5) ---------------
# Four rows were transmitted verbatim inside a slice file; the committed object
# holds those row objects unchanged and only adds the ``games`` envelope this
# adapter expects. They settle three questions the shaped fixture could not:
# quarters are points-in-period, a double-overtime row is explicit, and tips
# carry no offset.


def test_captured_rows_read_period_points_not_cumulative_totals():
    games = israel_ibl.discover_games(None, _board_fetch(_fixture_json("israel_ibl/board5_captured_rows.json")), 2027)
    by_id = {game.game_id: game for game in games}
    assert set(by_id) == {"IBL-26656", "IBL-26646", "IBL-26647", "IBL-26649"}
    played = israel_ibl.fetch_game_result(by_id["IBL-26647"], _board_fetch(
        _fixture_json("israel_ibl/board5_captured_rows.json")))
    actual = played.actual
    assert actual is not None
    # 15|22|14|18 against 16|27|24|25, finals 69-92: per-period by construction.
    assert actual.home_quarters == [15.0, 22.0, 14.0, 18.0]
    assert actual.away_quarters == [16.0, 27.0, 24.0, 25.0]
    assert (actual.home_final, actual.away_final) == (69, 92)
    assert actual.overtime_periods == 0
    assert actual.reconciles() == (True, "")


def test_captured_double_overtime_row_reconciles():
    board = _board_fetch(_fixture_json("israel_ibl/board5_captured_rows.json"))
    game = next(g for g in israel_ibl.discover_games(None, board, 2027) if g.game_id == "IBL-26656")
    actual = israel_ibl.fetch_game_result(game, board).actual
    assert actual is not None
    assert actual.home_quarters == [21.0, 18.0, 18.0, 18.0]
    assert actual.away_quarters == [20.0, 19.0, 21.0, 15.0]
    # 11|10 and 11|17: two extra periods summed, matching total_ot "2".
    assert (actual.home_overtime, actual.away_overtime) == (21.0, 28.0)
    assert actual.overtime_periods == 2
    assert (actual.home_final, actual.away_final) == (96, 103)
    assert actual.reconciles() == (True, "")


def test_captured_naive_tip_gets_the_recorded_jerusalem_offset():
    board = _board_fetch(_fixture_json("israel_ibl/board5_captured_rows.json"))
    game = next(g for g in israel_ibl.discover_games(None, board, 2027) if g.game_id == "IBL-26646")
    # 10/10/2026 20:15 local (IDT, UTC+3) is 17:15Z; the source carries no offset.
    assert game.scheduled_utc == "2026-10-10T17:15:00Z"
    assert game.provider_ids["israel_ibl"] == "26646"
    assert game.provider_ids["israel_assumed_timezone"] == "Asia/Jerusalem"
    assert game.season == "2027"


def test_an_unannounced_tip_is_its_own_fact_not_a_parse_error():
    """Run 45185698512: row IBL-26679 carried the Hebrew placeholder.

    The lane reported it as "is not HH:MM", which reads like a corrupt payload
    and sends the next reader hunting for a broken parser. The provider was
    telling us the time is not decided yet.
    """

    for marker in ("טרם נקבע", "TBD", " tba ", "-"):
        try:
            israel_ibl._tip_utc("22/11/2026", marker)
        except israel_ibl.TipTimeUnannounced as exc:
            assert "tip_time_unannounced" in str(exc)
        else:
            raise AssertionError(f"{marker!r} must be refused as unannounced")


def test_a_blank_tip_is_never_invented_as_midnight():
    # Unplayed fixture: no announced tip means it cannot be placed on a clock.
    try:
        israel_ibl._tip_utc("22/11/2026", "")
    except israel_ibl.TipTimeUnannounced as exc:
        assert "blank" in str(exc)
    else:
        raise AssertionError("a blank tip on an unplayed fixture must not become 00:00")

    # A settled row is different: its tip is incidental to grading, so the
    # documented midnight fallback still applies rather than losing the result.
    iso, _ = israel_ibl._tip_utc("22/11/2026", "", played=True)
    assert iso == "2026-11-21T22:00:00Z"  # midnight IST == 22:00Z the day before


def test_unannounced_tip_lands_as_a_scoped_gap_and_spares_the_rest_of_the_board():
    payload = _fixture_json("israel_ibl/board_2027.json")
    rows = payload["games"]
    assert rows, "fixture shape changed; update this test deliberately"
    victim = rows[0]
    original_time = victim["TimeOfGame"]
    victim["TimeOfGame"] = "טרם נקבע"
    try:
        games = israel_ibl.discover_games("2026-11-22", _board_fetch(payload), 2027)
        gaps = israel_ibl.last_gaps()
    finally:
        victim["TimeOfGame"] = original_time
    assert all(game.scheduled_utc != "2026-11-22T22:00:00Z" for game in games)
    assert any("tip_time_unannounced" in str(gap.get("detail", "")) for gap in gaps)


def test_an_adapter_that_says_nothing_is_reported_as_unknown_not_empty():
    """The six-lane silence from run 45185698512.

    JAPAN_B_LEAGUE, SPAIN_ACB, ITALY_LBA and BASKETBALL_AFRICA_LEAGUE each
    reported ``fixtures_found: 0`` with ``provider_health: []`` and no gap --
    three ways of saying nothing, all of which render as "no games today". The
    pipeline now refuses to read that as an empty slate.
    """

    from ingestion.providers import acb

    original = (acb.discover_games, acb.last_gaps, acb.last_probe)
    acb.discover_games = lambda *_a, **_k: []
    acb.last_gaps = lambda: []
    acb.last_probe = lambda: {}
    try:
        pipeline = Pipeline(
            PipelineConfig(league="SPAIN_ACB", date_yyyymmdd="20261123"),
            InMemoryStore(),
        )
        games = pipeline._discover_games()
    finally:
        acb.discover_games, acb.last_gaps, acb.last_probe = original

    assert games == []
    gap = next(g for g in pipeline.gaps if g.required_field == "official_schedule")
    assert "unknown, not empty" in gap.detail
    assert gap.reason.value == "unsupported"


# ---------------------------------------------------------------------------
# Season-board history backfill
#
# The board route is asked with ``board_round=0``: every round of the season,
# not one. Each played row already carries its quarter splits, so one request
# can reconcile a whole season -- which is exactly what the per-date lane throws
# away. Rows below come from the committed ``board5_captured_rows.json``.
# ---------------------------------------------------------------------------


def _season_board_fetch(payload: Any) -> Callable[[str], Any]:
    def fetch(url: str) -> Any:
        assert "basket.co.il/ws/ws.asmx/Games" in url
        return payload

    return fetch


def _israel_pipeline(fetch: Callable[[str], Any], **changes: Any):
    from ingestion.pipeline import Pipeline, PipelineConfig
    from ingestion.store import InMemoryStore

    values: dict[str, Any] = {
        "league": "ISRAEL_PREMIER_LEAGUE",
        "date_yyyymmdd": "20261123",
        "fixture_now_utc": "2026-11-23T09:00:00Z",
        "history_request_budget": 4,
    }
    values.update(changes)
    store = InMemoryStore()
    return Pipeline(PipelineConfig(**values), store, fetch=fetch), store


def test_backfill_ingests_the_whole_season_board_in_one_request():
    board = _fixture_json("israel_ibl/board5_captured_rows.json")["games"]
    played = [row for row in board if int(row.get("score_team1") or 0) + int(row.get("score_team2") or 0) > 0]
    pipeline, store = _israel_pipeline(_season_board_fetch(board))

    report = pipeline.backfill()

    deep = report["backfill"]["deep_history"]
    assert deep["status"] == "acquired"
    assert deep["rows_on_board"] == len(board)
    assert deep["finals_written"] == len(played) == deep["final_scores_written"]
    assert deep["finals_reconciled"] == len(played)
    assert deep["unreconciled_finals"] == 0
    # The summary and the detail agree, so the stage total cannot read zero
    # while the walk reports finals.
    assert report["finals_written"] == len(played)
    stored = store.list_games(league=League.ISRAEL_PREMIER_LEAGUE)
    assert len(stored) == len(played)
    assert all(game.actual is not None and game.actual.reconciles()[0] for game in stored)
    assert all(game.status is GameStatus.FINAL for game in stored)


def test_backfill_never_asks_for_one_day_and_gets_a_season():
    """The date filter is what made a full season look like three games."""

    board = _fixture_json("israel_ibl/board5_captured_rows.json")["games"]
    seen: list[str] = []

    def fetch(url: str) -> Any:
        seen.append(url)
        return board

    pipeline, _store = _israel_pipeline(fetch)
    pipeline.backfill()

    assert len(seen) == 1
    # board_round=0 is the whole-season sentinel already in the adapter's URL.
    assert "board_round=0" in seen[0]
    assert "team_id=0" in seen[0]


def test_an_unreconciled_final_is_counted_and_named_not_dropped():
    board = _fixture_json("israel_ibl/board5_captured_rows.json")["games"]
    broken = json.loads(json.dumps(board))
    broken[0]["score_team1"] = str(int(broken[0]["score_team1"]) + 7)
    pipeline, store = _israel_pipeline(_season_board_fetch(broken))

    report = pipeline.backfill()

    deep = report["backfill"]["deep_history"]
    assert deep["finals_written"] == len(board)
    assert deep["unreconciled_finals"] == 1
    assert deep["finals_reconciled"] == len(board) - 1
    gap = next(g for g in pipeline.gaps if g.required_field == "history_period_scores")
    assert "do not reconcile and cannot train the model" in gap.detail
    assert gap.provider == "israel_ibl"
    # It is still stored as the official final it is; it simply does not train.
    assert len(store.list_games(league=League.ISRAEL_PREMIER_LEAGUE)) == len(board)


def test_an_empty_board_is_a_provider_error_not_an_empty_season():
    pipeline, store = _israel_pipeline(_season_board_fetch({"games": []}))

    report = pipeline.backfill()

    assert report["backfill"]["deep_history"]["status"] == "provider_error"
    assert report["finals_written"] == 0
    assert store.list_games(league=League.ISRAEL_PREMIER_LEAGUE) == []
    gap = next(g for g in pipeline.gaps if g.required_field == "israel_season_board")
    assert gap.reason.value == "provider_error"


def test_history_backfill_is_disabled_without_a_request_budget():
    board = _fixture_json("israel_ibl/board5_captured_rows.json")["games"]
    pipeline, store = _israel_pipeline(_season_board_fetch(board), history_request_budget=0)

    report = pipeline.backfill()

    assert report["backfill"]["deep_history"]["status"] == "disabled_no_request_budget"
    assert store.list_games(league=League.ISRAEL_PREMIER_LEAGUE) == []


def test_israel_pipeline_attaches_betexplorer_sponsor_variants_across_runs(monkeypatch):
    from ingestion.models import BookSnapshot, Game, Market, Period
    from ingestion.pipeline import _resolve_book_game
    from ingestion.providers import betexplorer

    ness_ziona_game = Game(
        game_id="IBL-900001",
        league=League.ISRAEL_PREMIER_LEAGUE,
        season="2026-27",
        home_team_id="ibl:1",
        away_team_id="ibl:2",
        home_name="Ironi Hai Motors Ness Ziona",
        away_name="Hapoel IBI Tel Aviv",
        scheduled_utc="2026-12-05T17:15:00Z",  # 19:15 IST = 18:15 CET
        status=GameStatus.SCHEDULED,
    )
    ramat_gan_game = Game(
        game_id="IBL-900002",
        league=League.ISRAEL_PREMIER_LEAGUE,
        season="2026-27",
        home_team_id="ibl:3",
        away_team_id="ibl:4",
        home_name="Maccabi Cnaan Group Ramat Gan",
        away_name="Hapoel Maoz Daniel Holon",
        scheduled_utc="2026-12-05T18:15:00Z",  # 20:15 IST = 19:15 CET
        status=GameStatus.SCHEDULED,
    )
    games = [ness_ziona_game, ramat_gan_game]

    html = '''<table class="table-main table-main--leaguefixtures">
<tr><td class="table-main__datetime">05.12.2026 18:15</td>
<td class="h-text-left"><a href="/basketball/israel/super-league/nes-ziona-hapoel-tel-aviv/Isr11111/" class="in-match"><span>Nes Ziona</span> - <span>Hapoel Tel Aviv</span></a></td>
<td class="table-main__odds"><button data-odd="3.10"></button></td>
<td class="table-main__odds"><button data-odd="1.35"></button></td></tr>
<tr><td class="table-main__datetime">05.12.2026 19:15</td>
<td class="h-text-left"><a href="/basketball/israel/super-league/ramat-gan-holon/Isr22222/" class="in-match"><span>Maccabi Ironi Ramat Gan</span> - <span>Hapoel Holon</span></a></td>
<td class="table-main__odds"><button data-odd="1.95"></button></td>
<td class="table-main__odds"><button data-odd="1.85"></button></td></tr>
</table>'''

    monkeypatch.setattr(
        betexplorer,
        "_text_fetch",
        lambda _factory, _text_fetch=None: (lambda _url: html),
    )
    monkeypatch.setattr(israel_ibl, "discover_games", lambda *_args, **_kwargs: games)
    monkeypatch.setattr(israel_ibl, "last_gaps", lambda: [])

    pipeline, store = _israel_pipeline(
        _board_fetch({"games": []}),
        date_yyyymmdd="20261205",
        fixture_now_utc="2026-12-05T10:00:00Z",
    )
    for g in games:
        store.upsert_game(g)

    run1 = pipeline.pregame()
    assert run1["book_provider_status"]["betexplorer"]["snapshots_mapped"] == 2
    assert store.get_game(ness_ziona_game.game_id).provider_ids["betexplorer"] == "Isr11111"
    assert store.get_game(ramat_gan_game.game_id).provider_ids["betexplorer"] == "Isr22222"

    # Run 2: persisted provider_id branch still accepts the BetExplorer spellings.
    run2 = pipeline.pregame()
    assert run2["book_provider_status"]["betexplorer"]["identity_rejections"] == 0
    assert len(store.get_book_snapshots(ness_ziona_game.game_id)) == 1
    assert len(store.get_book_snapshots(ramat_gan_game.game_id)) == 1

    # Negative check: mismatched time (>30m) or non-matching away team is refused.
    bad_snap = BookSnapshot(
        game_id="betexplorer:Bad11111",
        provider="betexplorer",
        book="average",
        market=Market.MONEYLINE,
        period=Period.FULL_GAME,
        observed_utc="2026-12-05T10:00:00Z",
        home_price_decimal=2.0,
        away_price_decimal=1.8,
        provider_event_id="Bad11111",
        home_name="Nes Ziona",
        away_name="Hapoel Holon",
        scheduled_utc="2026-12-05T17:15:00Z",
    )
    assert _resolve_book_game(bad_snap, games)[0] is None
