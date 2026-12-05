"""ABA BetExplorer aggregate-price research lane.

The ABA route is deliberately independent of the canonical ABA League
schedule/result adapter. These tests exercise only the aggregate-price adapter
shape against a hermetic representative table, then prove that the pipeline
stamps research-only evidence onto a canonical ABA fixture.
"""

from __future__ import annotations

from forecasting.types import BookEvidence
from ingestion.league_registry import league_spec, price_evidence_policy
from ingestion.models import (
    Game,
    GameStatus,
    League,
    OperationalValidation,
    PriceProvenance,
    SourcePermission,
)
from ingestion.pipeline import Pipeline, PipelineConfig
from ingestion.providers import aba_liga, betexplorer
from ingestion.store import InMemoryStore


OBSERVED_UTC = "2026-11-20T12:00:00Z"
TARGET_DATE = "20261120"
MATCH_ID = "AbCdEf12"

# Contract-shaped table for the generic, already-live-verified BetExplorer
# moneyline parser. It is a hermetic parser fixture, not an ABA schedule/result
# source capture or a claim that the route supplies named-book evidence.
ABA_FIXTURES_HTML = f'''<table class="table-main table-main--leaguefixtures">
<tr><td class="table-main__datetime">20.11.2026 20:00</td>
<td class="h-text-left"><a href="/basketball/europe/admiralbet-aba-league/partizan-buducnost/{MATCH_ID}/" class="in-match"><span>Partizan</span> - <span>Buducnost</span></a></td>
<td class="table-main__odds"><button data-odd="1.55"></button></td>
<td class="table-main__odds"><button data-odd="2.50"></button></td></tr>
</table>'''


def _canonical_aba_game() -> Game:
    return Game(
        game_id="manual-aba-partizan-buducnost",
        league=League.ABA_LEAGUE,
        season="2026-27",
        home_team_id="partizan",
        away_team_id="buducnost",
        home_name="Partizan",
        away_name="Buducnost",
        scheduled_utc="2026-11-20T19:00:00Z",
        status=GameStatus.SCHEDULED,
        provider_ids={"betexplorer": MATCH_ID},
    )


def test_aba_registry_uses_official_canonical_source_but_keeps_research_prices_separate():
    spec = league_spec(League.ABA_LEAGUE)
    assert (
        spec.schedule_source,
        spec.results_source,
        spec.gate_schedule_source,
    ) == ("aba_liga", "aba_liga", "aba_liga")
    assert spec.book_providers == ("betexplorer", "betexplorer_direct")

    policy = price_evidence_policy(League.ABA_LEAGUE, "betexplorer")
    assert policy.price_provenance is PriceProvenance.AGGREGATE_CONSENSUS
    assert policy.source_permission is SourcePermission.UNRESOLVED
    assert policy.operational_validation is OperationalValidation.PROBATION
    assert "never a named-book ticket" in policy.detail


def test_aba_betexplorer_route_parses_only_prematch_aggregate_moneyline():
    snapshots = betexplorer.fetch_odds(
        "ABA_LEAGUE",
        TARGET_DATE,
        now_utc=OBSERVED_UTC,
        text_fetch=lambda _url: ABA_FIXTURES_HTML,
    )

    assert betexplorer.FIXTURES_URLS["ABA_LEAGUE"].endswith("/europe/admiralbet-aba-league/fixtures/")
    assert betexplorer.evidence_for("ABA_LEAGUE") == betexplorer.ABA_EVIDENCE
    assert len(snapshots) == 1
    snapshot = snapshots[0]
    assert snapshot.provider_event_id == MATCH_ID
    assert snapshot.scheduled_utc == "2026-11-20T19:00:00Z"
    assert snapshot.home_name == "Partizan Mozzart Bet Belgrade"
    assert snapshot.away_name == "Buducnost"
    assert (snapshot.home_price_decimal, snapshot.away_price_decimal) == (1.55, 2.50)
    assert snapshot.price_provenance is PriceProvenance.AGGREGATE_CONSENSUS
    assert snapshot.source_permission is SourcePermission.UNRESOLVED
    assert snapshot.operational_validation is OperationalValidation.PROBATION


def test_aba_pipeline_maps_and_restamps_aggregate_evidence(monkeypatch):
    store = InMemoryStore()
    game = _canonical_aba_game()
    store.upsert_game(game)
    monkeypatch.setattr(
        betexplorer,
        "_text_fetch",
        lambda _factory, _text_fetch=None: (lambda _url: ABA_FIXTURES_HTML),
    )
    monkeypatch.setattr(aba_liga, "discover_games", lambda *_args, **_kwargs: [game])
    monkeypatch.setattr(aba_liga, "last_gaps", lambda: [])

    report = Pipeline(
        PipelineConfig(
            league="ABA_LEAGUE",
            date_yyyymmdd=TARGET_DATE,
            fixture_now_utc=OBSERVED_UTC,
        ),
        store,
        fetch=lambda _url: {},
    ).pregame()

    snapshots = store.get_book_snapshots(game.game_id)
    assert len(snapshots) == 1
    snapshot = snapshots[0]
    assert snapshot.game_id == game.game_id
    assert snapshot.provider_event_id == MATCH_ID
    assert snapshot.price_provenance is PriceProvenance.AGGREGATE_CONSENSUS
    assert snapshot.source_permission is SourcePermission.UNRESOLVED
    assert snapshot.operational_validation is OperationalValidation.PROBATION
    # Operator decision 2026-11-22: an aggregate consensus quote may price a
    # paper leg. What it may never do is pass itself off as a bookmaker's own
    # quote, so the provenance and the label are asserted either side of it.
    evidence = BookEvidence.from_snapshot(snapshot, frozen=False)
    assert evidence.ticket_price_eligible
    assert evidence.price_provenance is PriceProvenance.AGGREGATE_CONSENSUS
    assert "NOT A NAMED-BOOK QUOTE" in evidence.price_provenance_label

    assert report["book_provider_status"]["betexplorer"]["status"] == "fetched"
    assert report["book_provider_status"]["betexplorer"]["snapshots_mapped"] == 1
    assert not any(gap["required_field"] == "official_schedule" for gap in report["gaps"])


def test_aba_pipeline_attaches_board_spellings_across_first_and_repeat_runs(monkeypatch):
    """Unmapped board spellings join via _team_names_agree and stay valid once provider_ids persist."""

    store = InMemoryStore()
    buducnost_game = Game(
        game_id="aba-2026-12-05-buducnost-krka",
        league=League.ABA_LEAGUE,
        season="2026-27",
        home_team_id="aba_liga:team:12",
        away_team_id="aba_liga:team:21",
        home_name="Budućnost VOLI",
        away_name="Krka",
        scheduled_utc="2026-12-05T17:00:00Z",  # 18:00 CET
        status=GameStatus.SCHEDULED,
    )
    siroki_game = Game(
        game_id="aba-2026-12-05-siroki-fmp",
        league=League.ABA_LEAGUE,
        season="2026-27",
        home_team_id="aba_liga:team:31",
        away_team_id="aba_liga:team:32",
        home_name="HKK Široki TT Kabeli",
        away_name="FMP MrBit",
        scheduled_utc="2026-12-05T18:00:00Z",  # 19:00 CET
        status=GameStatus.SCHEDULED,
    )
    games = [buducnost_game, siroki_game]
    for g in games:
        store.upsert_game(g)

    html = '''<table class="table-main table-main--leaguefixtures">
<tr><td class="table-main__datetime">05.12.2026 18:00</td>
<td class="h-text-left"><a href="/basketball/europe/admiralbet-aba-league/buducnost-krka/AbCd1111/" class="in-match"><span>Buducnost</span> - <span>KK Krka Novo Mesto</span></a></td>
<td class="table-main__odds"><button data-odd="1.15"></button></td>
<td class="table-main__odds"><button data-odd="5.40"></button></td></tr>
<tr><td class="table-main__datetime">05.12.2026 19:00</td>
<td class="h-text-left"><a href="/basketball/europe/admiralbet-aba-league/siroki-fmp/AbCd2222/" class="in-match"><span>Siroki Brijeg</span> - <span>FMP Beograd</span></a></td>
<td class="table-main__odds"><button data-odd="2.35"></button></td>
<td class="table-main__odds"><button data-odd="1.60"></button></td></tr>
</table>'''

    monkeypatch.setattr(
        betexplorer,
        "_text_fetch",
        lambda _factory, _text_fetch=None: (lambda _url: html),
    )
    monkeypatch.setattr(aba_liga, "discover_games", lambda *_args, **_kwargs: games)
    monkeypatch.setattr(aba_liga, "last_gaps", lambda: [])

    cfg = PipelineConfig(
        league="ABA_LEAGUE",
        date_yyyymmdd="20261205",
        fixture_now_utc="2026-12-05T10:00:00Z",
    )
    # Run 1: unmapped name-resolution branch persists provider_ids["betexplorer"].
    run1 = Pipeline(cfg, store, fetch=lambda _url: {}).pregame()
    assert run1["book_provider_status"]["betexplorer"]["snapshots_mapped"] == 2
    assert store.get_game(buducnost_game.game_id).provider_ids["betexplorer"] == "AbCd1111"
    assert store.get_game(siroki_game.game_id).provider_ids["betexplorer"] == "AbCd2222"

    # Run 2: primary provider-ID branch must still accept the same board spellings.
    run2 = Pipeline(cfg, store, fetch=lambda _url: {}).pregame()
    assert run2["book_provider_status"]["betexplorer"]["identity_rejections"] == 0
    assert len(store.get_book_snapshots(buducnost_game.game_id)) == 1
    assert len(store.get_book_snapshots(siroki_game.game_id)) == 1


def test_aba_pipeline_refuses_reversed_teams_or_out_of_tolerance_tip():
    from ingestion.models import BookSnapshot, Market, Period
    from ingestion.pipeline import _resolve_book_game

    game = Game(
        game_id="aba-buducnost-krka",
        league=League.ABA_LEAGUE,
        season="2026-27",
        home_team_id="1",
        away_team_id="2",
        home_name="Budućnost VOLI",
        away_name="Krka",
        scheduled_utc="2026-12-05T17:00:00Z",
        status=GameStatus.SCHEDULED,
    )
    reversed_snap = BookSnapshot(
        game_id="betexplorer:Rev11111",
        provider="betexplorer",
        book="average",
        market=Market.MONEYLINE,
        period=Period.FULL_GAME,
        observed_utc="2026-12-05T10:00:00Z",
        home_price_decimal=5.40,
        away_price_decimal=1.15,
        provider_event_id="Rev11111",
        home_name="KK Krka Novo Mesto",
        away_name="Buducnost",
        scheduled_utc="2026-12-05T17:00:00Z",
    )
    late_snap = BookSnapshot(
        game_id="betexplorer:Late1111",
        provider="betexplorer",
        book="average",
        market=Market.MONEYLINE,
        period=Period.FULL_GAME,
        observed_utc="2026-12-05T10:00:00Z",
        home_price_decimal=1.15,
        away_price_decimal=5.40,
        provider_event_id="Late1111",
        home_name="Buducnost",
        away_name="KK Krka Novo Mesto",
        scheduled_utc="2026-12-05T18:00:00Z",  # 60m away > 30m tolerance
    )
    assert _resolve_book_game(reversed_snap, [game])[0] is None
    assert _resolve_book_game(late_snap, [game])[0] is None
