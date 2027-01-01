from __future__ import annotations

from dataclasses import replace
from datetime import datetime, timedelta, timezone
import itertools
import math

import pytest

from forecasting.accas import build_accas, filter_paper_candidate_picks
from forecasting.harness import resolve_calibration_twins
from forecasting.harness import (
    CalibrationConfig,
    apply_profiles,
    build_profiles,
    calibration_population_diagnostics,
)
from forecasting.model import ForecastConfig, HistoryModel
import forecasting.service as forecasting_service_module
from forecasting.service import MarketForecastService
from forecasting.types import BookEvidence, Forecast, grade_forecast, opposite_selection
from ingestion.models import (
    ActualResult,
    PriceProvenance,
    BookSnapshot,
    Game,
    GameStatus,
    League,
    Market,
    Period,
    PeriodKind,
    Prediction,
)
from ingestion.store import InMemoryStore

UTC = timezone.utc
AS_OF = datetime(2026, 1, 30, 20, tzinfo=UTC)


def iso(value: datetime) -> str:
    return value.isoformat().replace("+00:00", "Z")


def _game(game_id: str, tip: datetime, final: bool, index: int) -> Game:
    home_quarters = [28, 27, 29, 26]
    away_quarters = [22 + index % 2, 23, 21, 24]
    actual = None
    if final:
        actual = ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=home_quarters,
            away_quarters=away_quarters,
            home_final=sum(home_quarters),
            away_final=sum(away_quarters),
            source="official-test",
        )
    return Game(
        game_id=game_id,
        league=League.NBA,
        season="2026",
        home_team_id=f"h{index % 4}",
        away_team_id=f"a{index % 4}",
        home_name=f"Home {index % 4}",
        away_name=f"Away {index % 4}",
        scheduled_utc=iso(tip),
        status=GameStatus.FINAL if final else GameStatus.SCHEDULED,
        actual=actual,
    )


def _snapshot(
    game_id: str,
    market: Market,
    period: Period,
    observed: datetime,
    **values,
) -> BookSnapshot:
    return BookSnapshot(
        game_id=game_id,
        provider="theoddsapi",
        book="testbook",
        market=market,
        period=period,
        observed_utc=iso(observed),
        **values,
    )


def test_opposite_selection_only_returns_unique_outcomes():
    assert opposite_selection("moneyline", "full_game", "home") == "away"
    assert opposite_selection("moneyline", "H1", "home") is None
    assert opposite_selection("moneyline", "full_game", "home", has_draw=True) is None
    assert opposite_selection("spread", "Q1", "home") == "away"
    assert opposite_selection("total", "full_game", "over") == "under"
    assert opposite_selection("highest_quarter", "full_game", "Q1") is None


def test_forecast_serialization_keeps_two_sided_snapshot_and_scope():
    snapshot = _snapshot(
        "quote-round-trip",
        Market.TOTAL,
        Period.FULL_GAME,
        AS_OF - timedelta(hours=1),
        line=220.5,
        over_price_decimal=1.91,
        under_price_decimal=2.02,
    )
    evidence = BookEvidence.from_snapshot(snapshot, frozen=True)
    forecast = Forecast(
        game_id="quote-round-trip",
        league="NBA",
        scheduled_utc=iso(AS_OF + timedelta(hours=2)),
        home_name="Home",
        away_name="Away",
        market=Market.TOTAL.value,
        period=Period.FULL_GAME.value,
        selection="over",
        raw_probability=0.6,
        alternative_probabilities={"over": 0.6, "under": 0.4},
        source="test-model",
        line=220.5,
        book=evidence,
    )
    row = forecast.to_dict()

    assert forecast.opposite_decimal_price == 2.02
    assert row["book"]["side_prices"] == {
        "home": None,
        "away": None,
        "draw": None,
        "over": 1.91,
        "under": 2.02,
    }
    assert row["book"]["game_id"] == "quote-round-trip"
    assert row["book"]["market"] == "total"
    assert row["book"]["period"] == "full_game"
    assert row["book"]["line"] == 220.5
    assert evidence.price_for("home") is None


def populated_store(
    *, finals: int = 12, upcoming: int = 3, as_of: datetime = AS_OF
) -> InMemoryStore:
    store = InMemoryStore()
    start = datetime(2026, 1, 1, 22, tzinfo=UTC)
    for index in range(finals + upcoming):
        final = index < finals
        tip = (
            start + timedelta(days=2 * index)
            if final
            else as_of + timedelta(hours=2 + 3 * (index - finals))
        )
        game_id = f"g{index}"
        game = _game(game_id, tip, final, index)
        store.upsert_game(game)
        observed = tip - timedelta(hours=2) if final else as_of - timedelta(hours=2)
        store.upsert_prediction(
            Prediction(
                game_id=game_id,
                provider="espn",
                observed_utc=iso(observed),
                model="espn-bpi",
                model_version="adapter:espn-bpi",
                produced_by="ESPN BPI",
                prob_home=0.65,
                prob_away=0.35,
                expected_home_score=110,
                expected_away_score=90,
                expected_margin=20,
                expected_total=200,
            ),
            frozen=final,
        )
        book_observed = tip - timedelta(hours=1) if final else as_of - timedelta(hours=1)
        snapshots = [
            _snapshot(
                game_id,
                Market.MONEYLINE,
                Period.FULL_GAME,
                book_observed,
                home_price_decimal=1.7,
                away_price_decimal=2.2,
            ),
            _snapshot(
                game_id,
                Market.MONEYLINE,
                Period.H1,
                book_observed,
                home_price_decimal=1.8,
                away_price_decimal=2.1,
                draw_price_decimal=12.0,
            ),
            _snapshot(
                game_id,
                Market.TOTAL,
                Period.FULL_GAME,
                book_observed,
                line=195.5,
                over_price_decimal=1.91,
                under_price_decimal=1.91,
            ),
            _snapshot(
                game_id,
                Market.SPREAD,
                Period.FULL_GAME,
                book_observed,
                line=-1.5,
                home_price_decimal=1.91,
                away_price_decimal=1.91,
            ),
        ]
        for period in (Period.Q1, Period.Q2, Period.Q3, Period.Q4):
            snapshots.extend(
                [
                    _snapshot(
                        game_id,
                        Market.TOTAL,
                        period,
                        book_observed,
                        line=45.5,
                        over_price_decimal=1.91,
                        under_price_decimal=1.91,
                    ),
                    _snapshot(
                        game_id,
                        Market.SPREAD,
                        period,
                        book_observed,
                        line=-1.5,
                        home_price_decimal=1.91,
                        away_price_decimal=1.91,
                    ),
                ]
            )
        for snapshot in snapshots:
            store.upsert_book_snapshot(snapshot, frozen=final)
    return store


def service(
    store: InMemoryStore,
    *,
    result_available_after_hours: int = 4,
    min_calibration_samples: int = 3,
    paper_pick_history: list[Forecast] | None = None,
) -> MarketForecastService:
    return MarketForecastService(
        store,
        League.NBA,
        forecast_config=ForecastConfig(
            min_history_games=3,
            min_residual_games=3,
            team_prior_games=1.0,
            training_window=50,
            residual_window=30,
            result_available_after_hours=result_available_after_hours,
        ),
        calibration_config=CalibrationConfig(
            min_samples=min_calibration_samples,
            prior_strength=2,
            calibration_epoch_utc="2026-01-01T00:00:00Z",
        ),
        paper_pick_history=paper_pick_history,
    )


def test_all_old_markets_are_forecast_and_accas_use_calibrated_probabilities():
    report_as_of = datetime(2026, 3, 5, 20, tzinfo=UTC)
    report = service(populated_store(finals=28, as_of=report_as_of)).build_report(
        as_of_utc=iso(report_as_of),
        acca_legs=2,
        acca_limit=4,
        paper_max_claimed_edge=None,
    )
    current = [row for row in report["forecasts"] if row["game_id"] == "g28"]
    markets = {(row["period"], row["market"]) for row in current}
    assert ("full_game", "moneyline") in markets
    assert ("H1", "moneyline") in markets
    assert ("full_game", "total") in markets
    assert ("full_game", "spread") in markets
    assert ("full_game", "highest_quarter") in markets
    full_game_moneyline_sources = {
        row["model"]
        for row in current
        if row["market"] == "moneyline" and row["period"] == "full_game"
    }
    assert full_game_moneyline_sources == {
        "provider:espn",
        "team_history_empirical",
    }
    for period in ("Q1", "Q2", "Q3", "Q4"):
        assert (period, "total") in markets
        assert (period, "spread") in markets

    assert report["walk_forward"]["method"] == "prequential_by_scheduled_tip"
    assert report["walk_forward"]["graded_forecasts"] > 0
    assert report["walk_forward"]["segments"]
    assert report["walk_forward"]["raw_metrics"]["brier_score"] is not None
    replay_diagnostics = report["walk_forward"]["replay_diagnostics"]
    assert replay_diagnostics["forecast_replay"]["graded_forecasts"] == report[
        "walk_forward"
    ]["graded_forecasts"]
    assert replay_diagnostics["calibration_population"]["input_records"] == replay_diagnostics[
        "result_availability"
    ]["available_for_profile_filtering"]
    assert sum(
        segment["profile_n"] + segment["diagnostic_profile_n"]
        for segment in replay_diagnostics["segments"]
    ) == sum(segment["n"] for segment in report["walk_forward"]["segments"])
    assert sum(
        segment["current_forecasts_no_history"] for segment in replay_diagnostics["segments"]
    ) == sum(row["calibration"]["status"] == "no_history" for row in report["forecasts"])
    accas = report["accas"]["results"]
    assert accas
    # Ranking is the probability/price blend, so joint probability is no longer
    # monotonic across the returned tickets; the score is.
    scores = [row["ranking_score"] for row in accas]
    assert scores == sorted(scores, reverse=True)
    for acca in accas:
        assert len({leg["game_id"] for leg in acca["legs"]}) == 2
        assert all(leg["book"]["selected_decimal_price"] for leg in acca["legs"])
        assert acca["ranking_metric"] == "probability_price_blend"
        assert acca["ranking_price_weight"] == 0.15
        assert acca["ranking_status"] == "highest_estimated_not_guaranteed"
        assert acca["provisional_sample_gate_bypassed"] is False
    assert report["accas"]["strict_results"] == accas
    assert report["accas"]["paper_results"]
    pick_filter = report["accas"]["paper_pick_filter"]
    assert pick_filter["qualifying_pick_count"] >= 1
    assert report["accas"]["paper_single_pick_count"] == pick_filter["qualifying_pick_count"]
    assert len(report["accas"]["paper_single_picks"]) == pick_filter["qualifying_pick_count"]
    for single in report["accas"]["paper_single_picks"]:
        assert (
            pick_filter["candidate_band_details"][single["forecast_id"]]["qualifies"]
            is True
        )
        assert single["individual_pick_roi_band"]["qualifies"] is True
    assert all(
        row["provisional_sample_gate_bypassed"] is False
        for row in report["accas"]["paper_results"]
    )
    used_paper_leg_keys = set()
    for acca in report["accas"]["paper_results"]:
        assert acca["individual_pick_filter"] == pick_filter
        for leg in acca["legs"]:
            band = pick_filter["candidate_band_details"][leg["forecast_id"]]
            assert band["qualifies"] is True
            assert band["historical_pick_count"] >= 1
            assert band["market"] == leg["market"]
            assert band["probability_band"]
            assert band["individual_odds_band"]
        leg_keys = {_paper_leg_key(leg) for leg in acca["legs"]}
        assert used_paper_leg_keys.isdisjoint(leg_keys)
        assert acca["ticket_leg_reuse_policy"] == (
            "no_reused_wager_selections_or_opposing_game_sides"
        )
        used_paper_leg_keys.update(leg_keys)
    assert report["accas"]["paper_ticket_leg_reuse_policy"] == (
        "no_reused_wager_selections_or_opposing_game_sides"
    )


def test_walk_forward_diagnostics_explain_epoch_exclusions_for_current_segments():
    replay = MarketForecastService(
        populated_store(finals=12, upcoming=3),
        League.NBA,
        forecast_config=ForecastConfig(
            min_history_games=3,
            min_residual_games=3,
            team_prior_games=1.0,
            training_window=50,
            residual_window=30,
        ),
        calibration_config=CalibrationConfig(
            min_samples=3,
            prior_strength=2,
            calibration_epoch_utc="2099-01-01T00:00:00Z",
        ),
    ).build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)

    walk_forward = replay["walk_forward"]
    diagnostics = walk_forward["replay_diagnostics"]
    population = diagnostics["calibration_population"]
    assert replay["forecast_count"] > 0
    assert diagnostics["forecast_replay"]["generated_forecasts"] > 0
    assert diagnostics["forecast_replay"]["graded_forecasts"] == walk_forward["graded_forecasts"]
    assert diagnostics["result_availability"]["available_for_profile_filtering"] > 0
    assert population["input_records"] == diagnostics["result_availability"][
        "available_for_profile_filtering"
    ]
    assert population["excluded_before_epoch"] == population["input_records"]
    assert walk_forward["segments"] == []

    current_segment = next(
        row for row in diagnostics["segments"] if row["current_forecasts"] > 0
    )
    assert current_segment["current_forecasts_no_history"] == current_segment[
        "current_forecasts"
    ]
    assert current_segment["profile_n"] == 0
    assert current_segment["sample_status"] == "zero_n"
    assert current_segment["zero_n_reason"] == "all_available_forecasts_precede_calibration_epoch"


def test_walk_forward_diagnostics_count_result_delay_withheld_replay_rows():
    as_of = datetime(2026, 1, 23, 23, tzinfo=UTC)
    replay = MarketForecastService(
        populated_store(finals=12, upcoming=0),
        League.NBA,
        forecast_config=ForecastConfig(
            min_history_games=3,
            min_residual_games=3,
            team_prior_games=1.0,
            training_window=50,
            residual_window=30,
            result_available_after_hours=4,
        ),
        calibration_config=CalibrationConfig(
            min_samples=3,
            prior_strength=2,
            calibration_epoch_utc="2026-01-01T00:00:00Z",
        ),
    ).build_report(as_of_utc=iso(as_of))

    diagnostics = replay["walk_forward"]["replay_diagnostics"]
    maturity = diagnostics["result_availability"]
    assert maturity["withheld_by_result_delay"] > 0
    assert maturity["graded_forecasts"] == (
        maturity["withheld_by_result_delay"]
        + maturity["available_for_profile_filtering"]
    )
    assert sum(row["withheld_by_result_delay"] for row in diagnostics["segments"]) == (
        maturity["withheld_by_result_delay"]
    )


def test_service_publishes_sample_only_candidates_as_picks():
    # 28 finals yields 25 prequential picks (>= 20 ROI-band minimum, still < 30 calibration minimum).
    report_as_of = datetime(2026, 3, 5, 20, tzinfo=UTC)
    report = service(
        populated_store(finals=28, as_of=report_as_of), min_calibration_samples=30
    ).build_report(
        as_of_utc=iso(report_as_of),
        acca_legs=2,
        acca_limit=4,
        paper_max_claimed_edge=None,
    )
    accas = report["accas"]

    assert accas["mode"] == "paper_only"
    assert accas["results_policy"] == "strict"
    assert accas["paper_results_policy"] == (
        "strict_plus_sample_only_provisional_and_positive_roi_bands"
        "_plus_NBA_calibrated_brier_skill_positive_EV_and_10_pick_market_period_band_gate"
    )
    assert accas["paper_ticket_leg_reuse_policy"] == (
        "no_reused_wager_selections_or_opposing_game_sides"
    )
    assert accas["paper_single_ticket_policy"] == (
        "freeze_one_unit_paper_single_only_when_exactly_one_"
        "roi_qualified_selection_exists"
    )
    pick_filter = accas["paper_pick_filter"]
    assert pick_filter["history_source"] == "prequential_settled_individual_forecasts"
    assert pick_filter["performance_basis"] == "settled_individual_picks_only_not_acca_outcomes"
    assert pick_filter["minimum_historical_pick_count_for_band"] == 10
    assert pick_filter["minimum_adjusted_roi"] == 0.02
    assert pick_filter["roi_band_granularity"] == "market_period"
    assert pick_filter["roi_history_eligible_only"] is True
    assert pick_filter["min_book_brier_edge"] == 0.002
    assert pick_filter["require_book_brier_se_margin"] is True
    assert pick_filter["allow_book_brier_non_inferior"] is True
    assert pick_filter["book_brier_se_cap"] == 0.01
    assert pick_filter["min_candidate_probability"] == 0.60
    assert pick_filter["min_candidate_odds"] == 1.30
    assert pick_filter["require_positive_expected_value"] is True
    assert pick_filter["maximum_segment_brier_score"] == 0.25
    # Cold-start store has 0 calibrated (n>=30) segments, so NBA does not deadlock.
    assert pick_filter["require_calibrated_segment"] is False
    assert pick_filter["candidate_pick_count"] >= pick_filter["qualifying_pick_count"]
    assert pick_filter["qualifying_pick_count"] >= 2
    # Operator decision 2026-11-22: a short walk-forward sample is an advisory.
    # These three priced rows are eligible picks and build real combinations;
    # nothing here claims the sample was sufficient.
    assert accas["eligible_games"] == accas["strict_eligible_games"] == 3
    assert accas["results"] and accas["strict_results"]
    assert accas["paper_results"]
    assert accas["paper_result_count"] == len(accas["paper_results"])
    assert accas["provisional_sample_only_rows"] == 0
    assert accas["paper_candidate_games"] == 3
    assert report["execution"]["external_betting_writes"] is False

    used_paper_leg_keys = set()
    for acca in accas["paper_results"]:
        assert acca["provisional_sample_gate_bypassed"] is False
        assert acca["provisional_leg_count"] == 0
        assert acca["ranking_status"] == "paper_only_strict_gates_passed"
        assert acca["ticket_leg_reuse_policy"] == (
            "no_reused_wager_selections_or_opposing_game_sides"
        )
        assert acca["individual_pick_filter"] == pick_filter
        leg_keys = {_paper_leg_key(leg) for leg in acca["legs"]}
        assert used_paper_leg_keys.isdisjoint(leg_keys)
        used_paper_leg_keys.update(leg_keys)
        for leg in acca["legs"]:
            assert leg["eligibility"]["acca_eligible"] is True
            assert leg["eligibility"]["reasons"] == []
            assert "insufficient_walk_forward_samples" in leg["eligibility"]["advisories"]
            assert leg["calibration"]["status"] == "provisional"
            assert 0 < leg["calibration"]["n"] < leg["calibration"]["minimum_samples"]
            assert leg["book"]["selected_decimal_price"] > 1.0
            band = pick_filter["candidate_band_details"][leg["forecast_id"]]
            assert band["qualifies"] is True
            # Either measured on settled picks, or an explicit cold start.
            # Never silently "qualified" with neither basis named.
            assert band["qualification_basis"] in {
                "measured_positive_recency_weighted_and_adjusted_roi",
                "cold_start_no_settled_history",
            }


def test_empty_settled_pick_audit_uses_past_only_prequential_roi_history():
    baseline = service(populated_store()).build_report(
        as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4
    )
    cold_start = service(
        populated_store(), paper_pick_history=[]
    ).build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)

    filter_report = cold_start["accas"]["paper_pick_filter"]
    assert filter_report["history_source"] == (
        "prequential_settled_individual_forecasts_cold_start_fallback"
    )
    assert filter_report["history_fallback"] == {
        "used": True,
        "from": "settled_pick_audit",
        "reason": "no_usable_settled_individual_pick_history",
        "settled_audit_usable_pick_count": 0,
    }
    assert filter_report["historical_unique_pick_count"] > 0
    assert cold_start["forecasts"] == baseline["forecasts"]
    assert cold_start["accas"]["strict_results"] == baseline["accas"]["strict_results"]
    assert [row["forecast_id"] for row in cold_start["accas"]["paper_single_picks"]] == [
        row["forecast_id"] for row in baseline["accas"]["paper_single_picks"]
    ]
    assert [
        tuple(leg["forecast_id"] for leg in ticket["legs"])
        for ticket in cold_start["accas"]["paper_results"]
    ] == [
        tuple(leg["forecast_id"] for leg in ticket["legs"])
        for ticket in baseline["accas"]["paper_results"]
    ]
    assert cold_start["execution"]["external_betting_writes"] is False

    usable_audit_row = _roi_forecast(
        "settled-audit-row",
        0.70,
        1.80,
        "win",
        scheduled_utc="2026-01-20T20:00:00Z",
    )
    audit_first = service(
        populated_store(), paper_pick_history=[usable_audit_row]
    ).build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)
    audit_filter = audit_first["accas"]["paper_pick_filter"]
    assert audit_filter["history_source"] == "settled_pick_audit"
    assert audit_filter["historical_unique_pick_count"] == 1
    assert "history_fallback" not in audit_filter


def test_service_falls_back_to_double_when_only_two_qualified_games_exist(monkeypatch):
    def two_game_filter(forecasts, historical_forecasts=(), **kwargs):
        candidates = []
        seen_games = set()
        for row in forecasts:
            if (
                row.eligibility.get("acca_eligible")
                and row.decimal_price is not None
                and row.game_id not in seen_games
            ):
                candidates.append(row)
                seen_games.add(row.game_id)
                if len(candidates) == 2:
                    break
        assert len(candidates) == 2
        details = {
            row.forecast_id: {
                "league": row.league,
                "market": row.market,
                "period": row.period,
                "model": row.source,
                "probability_band": "0.60-<0.70",
                "individual_odds_band": "1.50-<2.00",
                "candidate_pick_count": 2,
                "historical_pick_count": 1,
                "wins": 1,
                "losses": 0,
                "pushes": 0,
                "observed_roi": 0.8,
                "recency_weighted_roi": 0.8,
                "parent_roi": 0.0,
                "adjusted_roi": 0.2,
                "qualifies": True,
            }
            for row in candidates
        }
        return candidates, {
            "policy": "adaptive_recency_weighted_positive_individual_pick_roi_bands",
            "history_source": "settled_pick_audit",
            "performance_basis": "settled_individual_picks_only_not_acca_outcomes",
            "candidate_pick_count": 2,
            "candidate_band_count": 2,
            "qualifying_pick_count": 2,
            "qualifying_band_count": 2,
            "historical_unique_pick_count": 2,
            "candidate_band_details": details,
            "bands": list(details.values()),
            "status": "applied",
        }

    monkeypatch.setattr(
        forecasting_service_module, "filter_paper_candidate_picks", two_game_filter
    )
    report = service(populated_store()).build_report(
        as_of_utc=iso(AS_OF),
        acca_legs=3,
        acca_limit=4,
        paper_max_claimed_edge=None,
        paper_min_combined_odds=None,
    )

    accas = report["accas"]
    assert accas["requested_legs"] == 3
    assert accas["effective_paper_legs"] == 2
    assert accas["roi_qualified_single_games"] == 2
    assert len(accas["paper_single_picks"]) == 2
    assert accas["paper_results"]
    assert all(ticket["leg_count"] == 2 for ticket in accas["paper_results"])
    assert all(len(ticket["legs"]) == 2 for ticket in accas["paper_results"])


def test_service_keeps_one_roi_qualified_selection_as_single_not_a_forced_combo(monkeypatch):
    def one_pick_filter(forecasts, historical_forecasts=(), **kwargs):
        candidate = next(
            row
            for row in forecasts
            if row.eligibility.get("acca_eligible") and row.decimal_price is not None
        )
        band = {
            "league": candidate.league,
            "market": candidate.market,
            "period": candidate.period,
            "model": candidate.source,
            "probability_band": "0.60-<0.70",
            "individual_odds_band": "1.50-<2.00",
            "candidate_pick_count": 1,
            "historical_pick_count": 1,
            "wins": 1,
            "losses": 0,
            "pushes": 0,
            "observed_roi": 0.8,
            "recency_weighted_roi": 0.8,
            "parent_roi": 0.0,
            "adjusted_roi": 0.2,
            "qualifies": True,
        }
        return [candidate], {
            "candidate_pick_count": 1,
            "candidate_band_count": 1,
            "qualifying_pick_count": 1,
            "qualifying_band_count": 1,
            "historical_unique_pick_count": 1,
            "candidate_band_details": {candidate.forecast_id: band},
            "bands": [band],
            "status": "applied",
        }

    monkeypatch.setattr(
        forecasting_service_module, "filter_paper_candidate_picks", one_pick_filter
    )
    report = service(populated_store()).build_report(
        as_of_utc=iso(AS_OF), acca_legs=3, acca_limit=4
    )
    accas = report["accas"]

    assert accas["requested_legs"] == 3
    assert accas["effective_paper_legs"] is None
    assert accas["roi_qualified_single_games"] == 1
    assert accas["paper_single_pick_count"] == 1
    assert accas["paper_single_picks"][0]["individual_pick_roi_band"]["qualifies"] is True
    assert accas["paper_results"] == []
    assert accas["paper_result_count"] == 0
    assert accas["paper_single_ticket_policy"].startswith("freeze_one_unit_paper_single")
    assert report["execution"]["external_betting_writes"] is False


def test_service_stamps_model_config_and_runs_shadow_at_configured_delay():
    forecast_service = service(
        populated_store(finals=12, upcoming=3), result_available_after_hours=8
    )
    report = forecast_service.build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)

    shadow = report["walk_forward"]["shadow_challenger"]
    assert shadow["status"] == "ok"
    assert shadow["result_delay_hours"] == 8
    assert shadow["rows_evaluated"] > 0
    assert shadow["challenger_version"].startswith("recency-")

    current = report["forecasts"]
    model_row = next(row for row in current if row["model"] == "team_history_empirical")
    assert model_row["calibration_version"] == forecast_service.model.calibration_version
    assert model_row["calibration"]["calibration_version"] == forecast_service.model.calibration_version
    shadow_explanation = model_row["explanation"]["shadow_calibration"]
    assert shadow_explanation["challenger_version"] == shadow["challenger_version"]
    assert shadow_explanation["n"] > 0
    assert 0.01 <= shadow_explanation["candidate_probability"] <= 0.99

    assert all(row["calibration_version"] for row in current)
    provider_row = next(row for row in current if row["model"] == "provider:espn")
    assert provider_row["calibration_version"].startswith("provider_prediction-")
    assert (
        provider_row["explanation"]["segment"]["calibration_version"]
        == provider_row["calibration_version"]
    )
    assert provider_row["prediction"]["model"] == "espn-bpi"
    assert provider_row["prediction"]["model_version"] == "adapter:espn-bpi"
    assert provider_row["prediction"]["produced_by"] == "ESPN BPI"
    hybrid_row = next(
        row for row in current if row["model"].startswith("provider:espn+")
    )
    assert hybrid_row["calibration_version"].startswith("history_provider_hybrid-")

    forecasts_by_id = {row["forecast_id"]: row for row in current}
    for acca in report["accas"]["results"]:
        for leg in acca["legs"]:
            source = forecasts_by_id[leg["forecast_id"]]
            assert leg["calibrated_probability"] == source["calibrated_probability"]
            assert (
                leg["explanation"]["shadow_calibration"]["candidate_probability"]
                == source["explanation"]["shadow_calibration"]["candidate_probability"]
            )

@pytest.mark.parametrize("failure_stage", ["evaluation", "annotation"])
def test_shadow_failure_cannot_change_champion_or_acca_outputs(monkeypatch, failure_stage):
    forecast_service = service(populated_store(finals=12, upcoming=3))
    normal = forecast_service.build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)
    partially_annotated_history = []

    if failure_stage == "evaluation":
        def fail_evaluation(rows, *args, **kwargs):
            if rows:
                rows[0].shadow_calibration = {"partial": True}
                partially_annotated_history.extend(rows)
            raise RuntimeError("injected challenger failure")

        monkeypatch.setattr(
            forecasting_service_module, "prequential_shadow_evaluation", fail_evaluation
        )
    else:
        def fail_annotation(forecasts, profiles, config):
            forecasts[0].shadow_calibration = {"corrupt": True}
            raise RuntimeError("injected annotation failure")

        monkeypatch.setattr(
            forecasting_service_module, "annotate_recency_profiles", fail_annotation
        )

    degraded = forecast_service.build_report(
        as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4
    )
    assert degraded["walk_forward"]["shadow_challenger"] == {
        "status": "unavailable",
        "error_type": "RuntimeError",
    }
    if failure_stage == "evaluation":
        assert partially_annotated_history
        assert all(not row.shadow_calibration for row in partially_annotated_history)

    def champion_surface(report):
        return {
            row["forecast_id"]: (
                row["raw_probability"],
                row["calibrated_probability"],
                row["calibration"],
                row["eligibility"],
            )
            for row in report["forecasts"]
        }

    def acca_surface(report):
        return [
            (
                row["acca_id"],
                row["estimated_joint_win_probability"],
                tuple(leg["forecast_id"] for leg in row["legs"]),
            )
            for row in report["accas"]["results"]
        ]

    assert champion_surface(degraded) == champion_surface(normal)
    assert acca_surface(degraded) == acca_surface(normal)
    assert all(
        "shadow_calibration" not in row["explanation"]
        for row in degraded["forecasts"]
    )


def test_full_game_history_moneyline_earns_calibration_without_provider_history():
    store = populated_store(finals=12, upcoming=3)
    # This reproduces the live coverage gap: exact current books exist, but no
    # frozen provider-prediction archive exists from which to build calibration.
    store.predictions = {}
    store.frozen_predictions = {}
    # Remove every other priced market so a returned acca must use the new
    # full-game history surface rather than passing through H1/totals/spreads.
    for game_id, snapshots in list(store.books.items()):
        kept = {
            key: snapshot
            for key, snapshot in snapshots.items()
            if snapshot.market is Market.MONEYLINE and snapshot.period is Period.FULL_GAME
        }
        store.books[game_id] = kept
        store.frozen_books[game_id] = {
            key: value for key, value in store.frozen_books.get(game_id, {}).items() if key in kept
        }

    report = service(store).build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)
    rows = [
        row
        for row in report["forecasts"]
        if row["market"] == "moneyline"
        and row["period"] == "full_game"
        and row["model"] == "team_history_empirical"
    ]
    assert len(rows) == 3
    for row in rows:
        assert row["prediction"] is None
        assert row["training_games"] >= 3
        assert row["residual_games"] >= 3
        assert row["team_history"]["sufficient_for_accas"] is True
        assert row["calibration"]["n"] >= 3
        assert row["calibration"]["sufficient_for_accas"] is True
        assert row["book"]["selected_decimal_price"] == 1.7
        assert row["eligibility"]["acca_eligible"] is True
        assert row["eligibility"]["reasons"] == []

    segment = next(
        row
        for row in report["walk_forward"]["segments"]
        if row["league"] == "NBA"
        and row["market"] == "moneyline"
        and row["period"] == "full_game"
        and row["source"] == "team_history_empirical"
    )
    assert segment["n"] >= 3
    assert report["accas"]["results"]
    assert report["accas"]["eligible_games"] == 3
    for acca in report["accas"]["results"]:
        for leg in acca["legs"]:
            assert leg["market"] == "moneyline"
            assert leg["period"] == "full_game"
            assert leg["model"] == "team_history_empirical"


def test_league_prior_dominated_history_moneyline_is_a_labelled_pick():
    store = populated_store(finals=12, upcoming=3)
    store.predictions = {}
    store.frozen_predictions = {}
    for game_id, snapshots in list(store.books.items()):
        kept = {
            key: snapshot
            for key, snapshot in snapshots.items()
            if snapshot.market is Market.MONEYLINE and snapshot.period is Period.FULL_GAME
        }
        store.books[game_id] = kept
        store.frozen_books[game_id] = {
            key: value for key, value in store.frozen_books.get(game_id, {}).items() if key in kept
        }

    report = MarketForecastService(
        store,
        League.NBA,
        forecast_config=ForecastConfig(
            min_history_games=3,
            min_residual_games=3,
            training_window=50,
            residual_window=30,
        ),
        calibration_config=CalibrationConfig(min_samples=3, prior_strength=2, calibration_epoch_utc="2026-01-01T00:00:00Z"),
    ).build_report(as_of_utc=iso(AS_OF), acca_legs=2, acca_limit=4)
    rows = [
        row
        for row in report["forecasts"]
        if row["market"] == "moneyline"
        and row["period"] == "full_game"
        and row["model"] == "team_history_empirical"
    ]
    assert len(rows) == 3
    for row in rows:
        evidence = row["team_history"]
        assert evidence["required_effective_games_per_team"] == 8.0
        assert evidence["sufficient_for_accas"] is False
        # Operator decision 2026-11-22: a prior-dominated forecast is a pick
        # that says so, rather than a row that is silently discarded. The
        # team-history flag is still reported -- as an advisory.
        assert row["eligibility"]["acca_eligible"] is True
        assert row["eligibility"]["reasons"] == []
        assert "insufficient_team_specific_history" in row["eligibility"]["advisories"]
    assert report["accas"]["results"]
    assert report["accas"]["eligible_games"] == 3
    # Fallback rows cannot manufacture eligible calibration, but diagnostics pool is visible.
    assert report["walk_forward"]["segments"]
    assert all(
        s["pool"] == "league_prior_in_diagnostics_only" for s in report["walk_forward"]["segments"]
    )
    assert all(not s["sufficient_for_accas"] for s in report["walk_forward"]["segments"])


def test_expected_total_never_becomes_a_book_line():
    store = populated_store(upcoming=1)
    store.books["g12"] = {}
    store.frozen_books["g12"] = {}
    report = service(store).build_report(as_of_utc=iso(AS_OF))
    current = [row for row in report["forecasts"] if row["game_id"] == "g12"]
    assert not any(row["market"] == "total" for row in current)
    moneyline = next(
        row for row in current if row["market"] == "moneyline" and row["period"] == "full_game"
    )
    assert moneyline["book"] is None
    assert "no_exact_bookmaker_market" in moneyline["eligibility"]["reasons"]


def test_quarter_line_is_not_synthesized_for_other_periods():
    store = populated_store(upcoming=1)
    finals = store.list_games(league=League.NBA, status=GameStatus.FINAL)
    game = store.get_game("g12")
    book = _snapshot(
        game.game_id,
        Market.TOTAL,
        Period.Q1,
        AS_OF - timedelta(hours=1),
        line=45.5,
        over_price_decimal=1.91,
        under_price_decimal=1.91,
    )
    rows = HistoryModel(
        ForecastConfig(
            min_history_games=3,
            min_residual_games=3,
            training_window=50,
            residual_window=30,
        )
    ).lines(game, finals, [book], {})
    assert rows
    assert {row.period for row in rows} == {Period.Q1.value}


def test_default_history_has_no_global_200_game_cap_and_index_matches_reference():
    start = datetime(2024, 1, 1, 22, tzinfo=UTC)
    games = [
        _game(f"deep-{index:03d}", start + timedelta(days=index), True, index)
        for index in range(260)
    ]
    target_tip = start + timedelta(days=261)
    target = _game("deep-target", target_tip, False, 261)
    model = HistoryModel(
        ForecastConfig(
            min_history_games=10,
            min_residual_games=5,
            team_prior_games=2.0,
            residual_window=17,
            result_available_after_hours=4,
        )
    )
    history = model.available_history(
        games,
        scheduled_utc=iso(target_tip),
        as_of_utc=iso(target_tip + timedelta(hours=8)),
    )
    assert len(history) == 260

    indexed = model.baseline(target, history, Period.FULL_GAME)
    scanned = model.baseline(target, list(history), Period.FULL_GAME)
    assert indexed is not None and scanned is not None
    assert indexed.home == pytest.approx(scanned.home)
    assert indexed.away == pytest.approx(scanned.away)
    assert indexed.home_team_effective_games == pytest.approx(
        scanned.home_team_effective_games
    )
    assert indexed.away_team_effective_games == pytest.approx(
        scanned.away_team_effective_games
    )

    fast_margins, fast_totals = model._residuals(history, Period.FULL_GAME)
    reference_margins = []
    reference_totals = []
    for index, game in enumerate(list(history)):
        cutoff = datetime.fromisoformat(game.scheduled_utc.replace("Z", "+00:00")) - timedelta(
            hours=model.config.result_available_after_hours
        )
        priors = [
            prior
            for prior in list(history)[:index]
            if datetime.fromisoformat(prior.scheduled_utc.replace("Z", "+00:00")) <= cutoff
        ]
        baseline = model.baseline(game, priors, Period.FULL_GAME)
        actual = game.actual.home_final, game.actual.away_final
        if baseline is not None:
            reference_margins.append(actual[0] - actual[1] - baseline.margin)
            reference_totals.append(actual[0] + actual[1] - baseline.total)
    assert fast_margins == pytest.approx(reference_margins[-17:])
    assert fast_totals == pytest.approx(reference_totals[-17:])


def test_history_index_refreshes_when_mutable_source_sequence_grows():
    start = datetime(2024, 1, 1, 22, tzinfo=UTC)
    games = [
        _game(f"growing-{index}", start + timedelta(days=index), True, index)
        for index in range(3)
    ]
    model = HistoryModel(ForecastConfig(min_history_games=2, min_residual_games=1))
    target_tip = start + timedelta(days=5)
    first = model.available_history(
        games,
        scheduled_utc=iso(target_tip),
        as_of_utc=iso(target_tip + timedelta(hours=8)),
    )
    assert len(first) == 3

    games.append(_game("growing-3", start + timedelta(days=3), True, 3))
    refreshed = model.available_history(
        games,
        scheduled_utc=iso(target_tip),
        as_of_utc=iso(target_tip + timedelta(hours=8)),
    )
    assert len(refreshed) == 4
    assert refreshed[-1].game_id == "growing-3"


def test_provider_only_forecasts_do_not_need_internal_team_history():
    config = CalibrationConfig(
        min_samples=3,
        prior_strength=2,
        min_probability=0.5,
        calibration_epoch_utc=None,
    )
    records = [_forecast(f"provider-{i}", 0.8, outcome="win") for i in range(3)]
    # Even an incidental false history flag must not exclude provider-only
    # evidence from provider calibration.
    records[0].team_history = {"sufficient_for_accas": False}
    target = _forecast("provider-target", 0.8)
    provider_profile = build_profiles(records, config)
    apply_profiles([target], provider_profile, config)
    assert target.eligibility["acca_eligible"] is True
    assert "insufficient_team_specific_history" not in target.eligibility["reasons"]

    history_model_target = _forecast("history-target", 0.8)
    history_model_target.source = "team_history_empirical"
    apply_profiles([history_model_target], provider_profile, config)
    # Same advisory-not-refusal rule for a team-history forecast with thin
    # club evidence: it stays a pick and carries the shortfall on the row.
    assert history_model_target.eligibility["acca_eligible"] is True
    assert "insufficient_team_specific_history" in history_model_target.eligibility[
        "advisories"
    ]


def test_history_cutoff_excludes_future_and_not_yet_available_finals():
    store = populated_store(finals=4, upcoming=1)
    model = HistoryModel(ForecastConfig(result_available_after_hours=4))
    games = store.list_games(league=League.NBA)
    target = store.get_game("g4")
    history = model.available_history(
        games, scheduled_utc=target.scheduled_utc, as_of_utc=iso(AS_OF)
    )
    assert history
    for game in history:
        assert datetime.fromisoformat(
            game.scheduled_utc.replace("Z", "+00:00")
        ) <= datetime.fromisoformat(target.scheduled_utc.replace("Z", "+00:00")) - timedelta(
            hours=4
        )


def _forecast(game_id: str, probability: float, *, outcome=None) -> Forecast:
    return Forecast(
        game_id=game_id,
        league="NBA",
        scheduled_utc="2026-01-01T22:00:00Z",
        home_name="Home",
        away_name="Away",
        market="moneyline",
        period="full_game",
        selection="home",
        raw_probability=probability,
        alternative_probabilities={"home": probability, "away": 1 - probability},
        source="provider:test",
        book=BookEvidence(
            provider="test",
            book="book",
            observed_utc="2026-01-01T20:00:00Z",
            source_modified_utc=None,
            pre_match=True,
            main_line=True,
            frozen=True,
            prices={"home": 1.8},
        ),
        outcome=outcome,
    )


def test_a_ticket_leg_above_the_configured_ceiling_is_never_used():
    """The ceiling keeps the price-aware ranking inside credible quotes.

    2026-11-24 NCAA_M: the model rated Rice at p=72% against a 3.50 quote, a
    claimed +152% edge. A blend free to reach that leg assembled a 10.4 acca
    claiming +194% EV; with ``maxTicketLegOdds`` at 3.00 the same slate's best
    ticket was @2.09 at 48.9% joint probability.
    """

    from forecasting.accas import MAX_TICKET_LEG_DECIMAL
    from forecasting.bet_config import DEFAULTS

    assert MAX_TICKET_LEG_DECIMAL == DEFAULTS["maxTicketLegOdds"] == 3.0

    inside = [
        _roi_forecast("inside-a", 0.9, 2.9, None),
        _roi_forecast("inside-b", 0.9, 2.95, None),
    ]
    assert len(build_accas(inside, legs=2, limit=1)) == 1

    over = [
        _roi_forecast("over-a", 0.9, 3.01, None),
        _roi_forecast("over-b", 0.9, 2.95, None),
    ]
    assert build_accas(over, legs=2, limit=1) == []
    assert build_accas([_roi_forecast("over-c", 0.9, 15.0, None)], legs=2, limit=1) == []


def test_a_ticket_leg_below_the_configured_price_floor_is_never_used():
    """A leg that cannot pay for its own risk is not a leg.

    2026-11-24 NCAA_M: ESPN reports ``-100000`` (decimal ``1.001``) as the
    moneyline on lopsided games, and the probability-ranked builder used three of
    them for the card's headline "3-leg acca" at ``@1.003`` -- one full paper
    unit risked to return 0.3%. The floor is configuration
    (``minTicketLegOdds``), not a number buried in the builder, and the lane kept
    376 eligible priced picks at 1.20 or better on that same slate.
    """

    from forecasting.accas import MIN_TICKET_LEG_DECIMAL
    from forecasting.bet_config import DEFAULTS

    assert MIN_TICKET_LEG_DECIMAL == DEFAULTS["minTicketLegOdds"] == 1.2

    def priced(game_id: str, price: float, probability: float = 0.95) -> Forecast:
        return _roi_forecast(game_id, probability, price, None)

    sentinel = [priced(f"cheap-{index}", 1.001, 0.95) for index in range(3)]
    assert build_accas(sentinel, legs=2, limit=3) == []

    # Exactly at the floor is allowed; just under it is not.
    assert build_accas([priced("at-floor", 1.2)], legs=2, limit=1) == []
    under = [priced(f"under-{index}", 1.199, 0.95) for index in range(2)]
    assert build_accas(under, legs=2, limit=1) == []

    priced_pair = [priced("floor-a", 1.2), priced("floor-b", 1.21)]
    tickets = build_accas(priced_pair, legs=2, limit=1)
    assert len(tickets) == 1
    assert tickets[0]["combined_decimal_odds"] == pytest.approx(1.2 * 1.21, rel=1e-3)


def test_calibration_population_diagnostics_match_profile_admission_rules():
    config = CalibrationConfig(
        min_samples=30,
        prior_strength=2,
        calibration_epoch_utc="2026-11-10T00:00:00Z",
    )
    records = [
        _forecast("pre-epoch", 0.6, outcome="win"),
        _forecast("post-win", 0.6, outcome="win"),
        _forecast("post-loss", 0.6, outcome="loss"),
        _forecast("post-push", 0.6, outcome="push"),
        _forecast("team-history-fallback", 0.6, outcome="win"),
        _forecast("ungraded", 0.6),
        _forecast("invalid-time", 0.6, outcome="loss"),
    ]
    dates = (
        "2026-11-09T23:00:00Z",
        "2026-11-11T00:00:00Z",
        "2026-11-12T00:00:00Z",
        "2026-11-13T00:00:00Z",
        "2026-11-14T00:00:00Z",
        "2026-11-14T12:00:00Z",
        "not-a-date",
    )
    for record, scheduled_utc in zip(records, dates):
        record.scheduled_utc = scheduled_utc
        record.calibration_version = "test-model"
    records[4].source = "team_history_empirical"
    records[4].team_history = {"sufficient_for_accas": False}

    diagnostics = calibration_population_diagnostics(records, config)
    assert diagnostics["input_records"] == 7
    assert diagnostics["ungraded_records"] == 1
    assert diagnostics["graded_records"] == 6
    assert diagnostics["invalid_scheduled_times"] == 1
    assert diagnostics["excluded_before_epoch"] == 1
    assert diagnostics["epoch_eligible_records"] == 4
    assert diagnostics["team_history_insufficient_records"] == 1
    assert diagnostics["team_history_insufficient_samples"] == 1
    assert diagnostics["profile_pool_records"] == 3
    assert diagnostics["profile_pool_samples"] == 2
    assert diagnostics["profile_pool_pushes"] == 1

    key = records[1].versioned_segment_key
    profiles = build_profiles(records, config)
    assert profiles[key].n == diagnostics["profile_pool_samples"]
    assert profiles[key].pushes == diagnostics["profile_pool_pushes"]
    diagnostic_segment = diagnostics["segments"][0]
    assert diagnostic_segment["calibration_version"] == "test-model"
    assert diagnostic_segment["profile_pool_samples"] == profiles[key].n


def _roi_forecast(
    game_id: str,
    probability: float,
    price: float,
    outcome: str,
    *,
    market: str = "moneyline",
    period: str = "full_game",
    selection: str = "home",
    line: float | None = None,
    source: str = "provider:test",
    scheduled_utc: str = "2026-02-08T20:00:00Z",
) -> Forecast:
    scheduled = datetime.fromisoformat(scheduled_utc.replace("Z", "+00:00"))
    row = _forecast(game_id, probability, outcome=outcome)
    row.league = "NBA"
    row.market = market
    row.period = period
    row.selection = selection
    row.line = line
    row.source = source
    row.scheduled_utc = scheduled_utc
    row.calibrated_probability = probability
    row.eligibility = {"acca_eligible": True}
    assert row.book is not None
    row.book = replace(
        row.book,
        observed_utc=iso(scheduled - timedelta(hours=1)),
        prices={selection: price},
        game_id=game_id,
        market=market,
        period=period,
        line=line,
    )
    return row


def _twin(game_id: str, probability: float, *, n: int, sufficient: bool, version: str, eligible: bool, reasons):
    row = _roi_forecast(game_id, probability, 1.34, "win")
    row.calibration_version = version
    row.calibration = {"n": n, "sufficient_for_accas": sufficient}
    row.eligibility = {"acca_eligible": eligible, "reasons": list(reasons), "advisories": []}
    return row


def test_one_betting_key_yields_one_wager_eligible_row():
    """The probability floor must be a property of the bet, not of the model.

    2026-11-25 EuroLeague, every priced key: a `provider_prediction` twin at
    p≈0.484 blocked by the floor and a `team_history_empirical` twin at p≈0.548
    eligible — same fixture, market, period, side and price. Evaluating each row
    independently made the same bet both eligible and ineligible, so the floor
    was selectable by choosing a calibration. The row with more evidence wins and
    the other stays on the card as audit-only, disagreement stated.

    Not "strictest verdict wins": that is the same bug inverted, handing a veto
    to whichever model is worst and letting a lane block every bet by also
    emitting a pessimistic twin.
    """

    strong = _twin(
        "g1",
        0.548,
        n=32,
        sufficient=True,
        version="team_history_empirical-cb419eb48826",
        eligible=True,
        reasons=[],
    )
    weak = _twin(
        "g1",
        0.484,
        n=6,
        sufficient=False,
        version="provider_prediction-1a8e07eab6ae",
        eligible=False,
        reasons=["below_calibrated_probability_floor"],
    )

    resolved = resolve_calibration_twins([weak, strong])

    eligible = [row for row in resolved if row.eligibility["acca_eligible"]]
    assert len(eligible) == 1
    assert eligible[0] is strong
    assert "superseded_by_calibration_twin" in weak.eligibility["reasons"]
    assert weak.eligibility["superseded_by_forecast_id"] == strong.forecast_id
    assert (
        weak.eligibility["superseded_by_calibration_version"]
        == "team_history_empirical-cb419eb48826"
    )
    assert "calibration_twin_disagreement" in weak.eligibility["advisories"]

    # Same answer whichever order the lane emitted them in.
    strong_again = _twin(
        "g1",
        0.548,
        n=32,
        sufficient=True,
        version="team_history_empirical-cb419eb48826",
        eligible=True,
        reasons=[],
    )
    weak_again = _twin(
        "g1",
        0.484,
        n=6,
        sufficient=False,
        version="provider_prediction-1a8e07eab6ae",
        eligible=False,
        reasons=["below_calibrated_probability_floor"],
    )
    reversed_rows = resolve_calibration_twins([strong_again, weak_again])
    assert [row.eligibility["acca_eligible"] for row in reversed_rows] == [True, False]

    # A different bet on the same fixture is not a twin and keeps its verdict.
    other_selection = _roi_forecast("g1", 0.52, 1.98, "win", selection="away")
    other_selection.calibration_version = "team_history_empirical-cb419eb48826"
    other_selection.calibration = {"n": 32, "sufficient_for_accas": True}
    other_selection.eligibility = {"acca_eligible": True, "reasons": [], "advisories": []}
    untouched = resolve_calibration_twins([strong_again, other_selection])
    assert all(row.eligibility["acca_eligible"] for row in untouched)


def test_a_named_book_lane_never_prices_from_an_aggregate_consensus_quote():
    """The strict lane's declaration has to be code, not prose.

    EUROLEAGUE_STRICT_NAMED_BOOK_VALUE_TICKET_LANE has always printed
    `requires_named_book_quote: true` and "aggregate consensus quotes are
    excluded", while the shared policy accepts a consensus average so that
    aggregate-only lanes can price paper tickets. On 2026-11-25 the strict lane
    inherited that policy: 5 of its 11 eligible rows, and all four of its strict
    acca candidates, were priced on quotes the data itself labels "AGGREGATE
    CONSENSUS AVERAGE — NOT A NAMED-BOOK QUOTE". Nothing said so, because no
    reason token covers provenance.
    """

    named_book = _roi_forecast("g1", 0.60, 1.90, "win")
    consensus = _roi_forecast("g2", 0.60, 1.90, "win")
    consensus.book = replace(
        consensus.book, price_provenance=PriceProvenance.AGGREGATE_CONSENSUS
    )

    _, strict_report = filter_paper_candidate_picks(
        [named_book, consensus], as_of_utc="2026-02-08T19:00:00Z", require_named_book_quote=True
    )
    assert strict_report["require_named_book_quote"] is True
    assert strict_report["excluded_no_named_book_quote_count"] == 1
    assert strict_report["candidate_with_point_in_time_price_count"] == 1

    # The shared policy is unchanged: a lane that does not declare the stricter
    # contract still prices a consensus average, exactly as operator decision
    # 2026-11-22 intended for aggregate-only lanes.
    _, shared_report = filter_paper_candidate_picks(
        [named_book, consensus], as_of_utc="2026-02-08T19:00:00Z"
    )
    assert shared_report["require_named_book_quote"] is False
    assert shared_report["excluded_no_named_book_quote_count"] == 0
    assert shared_report["candidate_with_point_in_time_price_count"] == 2


def test_a_funnel_gap_between_eligible_and_calibrated_rows_is_explained():
    """`eligible_rows` may exceed `priced_and_calibrated_rows`, and must say why.

    2026-11-25 EuroLeague published `eligible_rows: 11` over
    `priced_and_calibrated_rows: 10` in one object. That is not a counting bug in
    either number: eligibility also admits rows whose calibration did not reach
    `sufficient_for_accas` (provisional admission, or a floor that passed on a
    thin sample). The funnel now counts that population, so the two numbers
    reconcile instead of contradicting.
    """

    row = _roi_forecast("g1", 0.60, 1.90, "win").to_dict()
    row["book"]["selected_decimal_price"] = 1.90
    row["calibration"] = {"sufficient_for_accas": False}
    row["eligibility"] = {"acca_eligible": True, "reasons": []}

    from forecasting.operator import _ticket_candidate_funnel

    funnel = _ticket_candidate_funnel({"forecasts": [row]})
    assert funnel["eligible_rows"] == 1
    assert funnel["priced_and_calibrated_rows"] == 0
    assert funnel["eligible_rows_without_calibration_sufficiency"] == 1
    assert funnel["funnel_reconciliation"] == {
        "eligible_rows_exceed_calibrated_rows": True,
        "explained_by_rows_admitted_without_calibration_sufficiency": 1,
        "unexplained_eligible_rows": 0,
    }


def _paper_leg_key(leg):
    return (
        leg["league"],
        leg["game_id"],
        leg["market"],
        leg["period"],
        leg["selection"],
        leg.get("line"),
    )


def test_market_accuracy_adjusts_confidence_and_eligibility():
    records = [_forecast(f"g{index}", 0.8, outcome="loss") for index in range(10)]
    config = CalibrationConfig(min_samples=5, prior_strength=2, calibration_epoch_utc="2026-01-01T00:00:00Z")
    profiles = build_profiles(records, config)
    profile = next(iter(profiles.values()))
    assert profile.observed_win_rate == 0
    assert profile.adjustment < 0
    calibrated = apply_profiles([_forecast("new", 0.8)], profiles, config)[0]
    assert calibrated.calibrated_probability < 0.8
    assert not calibrated.eligibility["acca_eligible"]


def test_acca_search_matches_brute_force_optimum():
    probabilities = [0.91, 0.55, 0.82, 0.74, 0.63, 0.88]
    forecasts = []
    for index, probability in enumerate(probabilities):
        row = _forecast(f"g{index}", probability)
        row.calibrated_probability = probability
        row.eligibility = {"acca_eligible": True}
        forecasts.append(row)
    actual = build_accas(forecasts, legs=3, limit=5)
    expected = []
    for combo in itertools.combinations(forecasts, 3):
        expected.append((math.prod(row.calibrated_probability for row in combo), combo))
    expected.sort(key=lambda item: item[0], reverse=True)
    assert len(actual) == 5
    for result, (probability, _) in zip(actual, expected[:5]):
        assert result["estimated_joint_win_probability"] == pytest.approx(probability, abs=1e-7)


def test_paper_accas_never_reuse_exact_wager_selections():
    forecasts = []
    for index, probability in enumerate((0.93, 0.90, 0.87, 0.84, 0.81, 0.78, 0.75)):
        row = _forecast(f"g{index}", probability)
        row.calibrated_probability = probability
        row.eligibility = {"acca_eligible": True}
        forecasts.append(row)

    analytical = build_accas(forecasts, legs=3, limit=5)
    assert len(analytical) == 5
    assert all("ticket_leg_reuse_policy" not in acca for acca in analytical)

    paper_tickets = build_accas(
        forecasts, legs=3, limit=5, require_disjoint_legs=True
    )
    assert len(paper_tickets) == 2
    used_leg_keys = set()
    for acca in paper_tickets:
        leg_keys = {_paper_leg_key(leg) for leg in acca["legs"]}
        assert len(leg_keys) == 3
        assert used_leg_keys.isdisjoint(leg_keys)
        assert acca["ticket_leg_reuse_policy"] == "no_reused_wager_selections"
        used_leg_keys.update(leg_keys)


def test_paper_tickets_can_reuse_a_game_with_a_different_selection():
    forecasts = []
    for game_id, selection, probability, source in (
        ("g0", "home", 0.92, "provider:primary"),
        ("g0", "home", 0.88, "provider:alternate"),
        ("g0", "away", 0.80, "provider:primary"),
        ("g1", "home", 0.90, "provider:primary"),
        ("g1", "away", 0.82, "provider:primary"),
    ):
        row = _forecast(game_id, probability)
        row.source = source
        row.selection = selection
        row.raw_probability = probability
        row.calibrated_probability = probability
        row.alternative_probabilities = (
            {"home": probability, "away": 1 - probability}
            if selection == "home"
            else {"home": 1 - probability, "away": probability}
        )
        assert row.book is not None
        row.book = replace(row.book, prices={"home": 1.8, "away": 1.8})
        row.eligibility = {"acca_eligible": True}
        forecasts.append(row)

    assert forecasts[0].forecast_id != forecasts[1].forecast_id
    tickets = build_accas(forecasts, legs=2, limit=5, require_disjoint_legs=True)
    assert len(tickets) == 2
    first_games = {leg["game_id"] for leg in tickets[0]["legs"]}
    second_games = {leg["game_id"] for leg in tickets[1]["legs"]}
    assert first_games == second_games == {"g0", "g1"}
    assert {(leg["game_id"], leg["selection"]) for leg in tickets[0]["legs"]} == {
        ("g0", "home"),
        ("g1", "home"),
    }
    assert {(leg["game_id"], leg["selection"]) for leg in tickets[1]["legs"]} == {
        ("g0", "away"),
        ("g1", "away"),
    }
    first_leg_keys = {_paper_leg_key(leg) for leg in tickets[0]["legs"]}
    second_leg_keys = {_paper_leg_key(leg) for leg in tickets[1]["legs"]}
    assert first_leg_keys.isdisjoint(second_leg_keys)


def test_paper_accas_admit_only_provisional_sample_only_legs():
    provisional = _forecast("g0", 0.74)
    provisional.calibrated_probability = 0.74
    provisional.calibration = {
        "status": "provisional",
        "n": 4,
        "minimum_samples": 30,
        "sufficient_for_accas": False,
    }
    provisional.eligibility = {
        "acca_eligible": False,
        "reasons": ["insufficient_walk_forward_samples"],
    }
    strict = _forecast("g1", 0.81)
    strict.calibrated_probability = 0.81
    strict.calibration = {
        "status": "calibrated",
        "n": 30,
        "minimum_samples": 30,
        "sufficient_for_accas": True,
    }
    strict.eligibility = {"acca_eligible": True, "reasons": []}

    assert build_accas([provisional, strict], legs=2, limit=1) == []
    paper = build_accas([provisional, strict], legs=2, limit=1, allow_provisional=True)
    assert len(paper) == 1
    assert paper[0]["provisional_sample_gate_bypassed"] is True
    assert paper[0]["provisional_leg_count"] == 1
    assert paper[0]["ranking_status"] == "paper_only_provisional_sample_gate_bypassed"
    assert {leg["game_id"] for leg in paper[0]["legs"]} == {"g0", "g1"}
    provisional.scheduled_utc = "2026-02-11T20:00:00Z"
    strict.scheduled_utc = "2026-02-11T20:00:00Z"
    as_of = "2026-02-11T12:00:00Z"
    filtered, quality = filter_paper_candidate_picks(
        [provisional, strict], as_of_utc=as_of
    )
    # Nothing has settled in this scope, so there is no ROI to require. The
    # cold-start admission lets the lane publish the picks it would otherwise
    # never be able to settle, and stamps that it did.
    assert {row.game_id for row in filtered} == {"g0", "g1"}
    assert quality["candidate_pick_count"] == 2
    assert quality["qualifying_pick_count"] == 2
    assert quality["status"] == "applied_cold_start_no_settled_history"
    assert quality["cold_start_admission"]["applied_this_run"] is True
    assert quality["cold_start_admission"]["admitted_band_count"] == 2
    # Turning the admission off restores the old deadlock exactly.
    _, strict_again = filter_paper_candidate_picks(
        [provisional, strict], as_of_utc=as_of, admit_cold_start_bands=False
    )
    assert strict_again["qualifying_pick_count"] == 0
    assert strict_again["status"] == "no_settled_historical_picks"

    strict_history = _roi_forecast(
        "past-strict", 0.81, 1.8, "win", scheduled_utc="2026-02-08T20:00:00Z"
    )
    filtered, quality = filter_paper_candidate_picks(
        [provisional, strict], [strict_history], as_of_utc=as_of
    )
    assert {row.game_id for row in filtered} == {"g1"}
    assert quality["candidate_pick_count"] == 2
    assert quality["qualifying_pick_count"] == 1
    assert quality["candidate_band_details"][strict.forecast_id]["historical_pick_count"] == 1
    assert quality["candidate_band_details"][provisional.forecast_id]["historical_pick_count"] == 0


def test_paper_roi_bands_start_from_positive_individual_pick_history():
    as_of = "2026-02-10T00:00:00Z"
    candidates = []
    for game_id, market, probability, price in (
        ("current-ml", "moneyline", 0.75, 1.30),
        ("current-total", "total", 0.55, 1.80),
        ("current-spread", "spread", 0.55, 1.80),
        ("unseen-ml", "moneyline", 0.55, 1.80),
    ):
        candidate = _roi_forecast(
            game_id,
            probability,
            price,
            "win",
            market=market,
            selection="over" if market == "total" else "home",
            line=220.5 if market == "total" else -1.5 if market == "spread" else None,
            scheduled_utc="2026-02-11T20:00:00Z",
        )
        candidates.append(candidate)

    history = []
    for index in range(6):
        history.append(
            _roi_forecast(
                f"hist-ml-{index}", 0.75, 1.30, "win", scheduled_utc="2026-02-08T20:00:00Z"
            )
        )
    for index in range(17):
        history.append(
            _roi_forecast(
                f"hist-total-win-{index}",
                0.55,
                1.95,
                "win",
                market="total",
                selection="over",
                line=220.5,
            )
        )
    for index in range(12):
        history.append(
            _roi_forecast(
                f"hist-total-loss-{index}",
                0.55,
                1.95,
                "loss",
                market="total",
                selection="over",
                line=220.5,
            )
        )
    for index in range(15):
        history.append(
            _roi_forecast(
                f"hist-spread-win-{index}",
                0.55,
                1.90,
                "win",
                market="spread",
                line=-1.5,
            )
        )
    for index in range(18):
        history.append(
            _roi_forecast(
                f"hist-spread-loss-{index}",
                0.55,
                1.90,
                "loss",
                market="spread",
                line=-1.5,
            )
        )
    duplicate_pick = replace(
        history[0], source="provider:other", calibrated_probability=0.74
    )
    history.append(duplicate_pick)
    duplicate_candidate = replace(
        candidates[0], source="provider:other", calibrated_probability=0.74
    )

    qualifying, summary = filter_paper_candidate_picks(
        [*candidates, duplicate_candidate],
        history,
        as_of_utc=as_of,
        history_source="settled_pick_audit",
    )
    assert summary["policy"] == "adaptive_recency_weighted_positive_individual_pick_roi_bands"
    assert summary["performance_basis"] == "settled_individual_picks_only_not_acca_outcomes"
    assert summary["historical_unique_pick_count"] == 68
    assert summary["minimum_historical_pick_count_for_band"] == 1
    assert summary["qualifying_pick_count"] == 2
    assert {row.game_id for row in qualifying} == {"current-ml", "current-total"}

    ml_band = summary["candidate_band_details"][candidates[0].forecast_id]
    total_band = summary["candidate_band_details"][candidates[1].forecast_id]
    spread_band = summary["candidate_band_details"][candidates[2].forecast_id]
    unseen_band = summary["candidate_band_details"][candidates[3].forecast_id]
    assert (ml_band["historical_pick_count"], ml_band["wins"], ml_band["losses"]) == (6, 6, 0)
    assert (total_band["historical_pick_count"], total_band["wins"], total_band["losses"]) == (29, 17, 12)
    assert ml_band["qualifies"] is True
    assert total_band["qualifies"] is True
    assert spread_band["recency_weighted_roi"] < 0
    assert spread_band["qualifies"] is False
    assert unseen_band["historical_pick_count"] == 0
    assert unseen_band["parent_roi"] > 0
    assert unseen_band["qualifies"] is False

    tickets = build_accas(qualifying, legs=2, limit=1)
    assert len(tickets) == 1


def test_paper_roi_band_corrects_itself_as_new_individual_picks_settle():
    as_of = "2026-02-10T00:00:00Z"
    candidate = _roi_forecast(
        "upcoming", 0.75, 1.30, "win", scheduled_utc="2026-02-11T20:00:00Z"
    )
    initial_history = [
        _roi_forecast("settled-win", 0.75, 1.30, "win")
    ]
    qualifying, initial = filter_paper_candidate_picks(
        [candidate], initial_history, as_of_utc=as_of
    )
    assert qualifying == [candidate]
    assert initial["candidate_band_details"][candidate.forecast_id]["historical_pick_count"] == 1

    new_losses = [
        _roi_forecast(f"settled-loss-{index}", 0.75, 1.30, "loss")
        for index in range(3)
    ]
    qualifying, updated = filter_paper_candidate_picks(
        [candidate], [*initial_history, *new_losses], as_of_utc=as_of
    )
    details = updated["candidate_band_details"][candidate.forecast_id]
    assert details["historical_pick_count"] == 4
    assert details["recency_weighted_roi"] < 0
    assert details["qualifies"] is False
    assert qualifying == []
    assert updated["status"] == "no_positive_historical_roi_band"


def test_paper_roi_filter_excludes_future_and_not_yet_available_settlements():
    as_of = "2026-02-10T00:00:00Z"
    candidate = _roi_forecast(
        "upcoming", 0.75, 1.30, "win", scheduled_utc="2026-02-11T20:00:00Z"
    )
    future = _roi_forecast(
        "future-win",
        0.75,
        1.30,
        "win",
        scheduled_utc="2026-02-10T20:00:00Z",
    )
    too_recent = _roi_forecast(
        "recent-win",
        0.75,
        1.30,
        "win",
        scheduled_utc="2026-02-09T23:00:00Z",
    )
    qualifying, summary = filter_paper_candidate_picks(
        [candidate], [future, too_recent], as_of_utc=as_of
    )
    # A future result and a result still inside its availability window are
    # never counted as history: the sample stays zero, and the band is admitted
    # only as an explicit cold start rather than on an imagined ROI.
    assert summary["historical_unique_pick_count"] == 0
    (band,) = summary["bands"]
    assert band["historical_pick_count"] == 0
    assert band["qualifies"] is True
    assert band["qualification_basis"] == "cold_start_no_settled_history"


@pytest.mark.parametrize(
    ("calibration", "reasons"),
    [
        (
            {
                "status": "provisional",
                "n": 4,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples", "no_exact_bookmaker_market"],
        ),
        (
            {
                "status": "provisional",
                "n": 4,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples", "insufficient_team_specific_history"],
        ),
        (
            {
                "status": "provisional",
                "n": 4,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples", "push_risk_requires_leg_void_rules"],
        ),
        (
            {
                "status": "provisional",
                "n": 4,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples", "below_calibrated_probability_floor"],
        ),
        (
            {
                "status": "provisional",
                "n": 0,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples"],
        ),
        (
            {
                "status": "no_history",
                "n": 0,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples"],
        ),
        (
            {
                "status": "provisional",
                "n": 30,
                "minimum_samples": 30,
                "sufficient_for_accas": False,
            },
            ["insufficient_walk_forward_samples"],
        ),
    ],
)
def test_paper_accas_do_not_bypass_other_gates_or_no_history(calibration, reasons):
    rejected = _forecast("g0", 0.74)
    rejected.calibrated_probability = 0.74
    rejected.calibration = calibration
    rejected.eligibility = {"acca_eligible": False, "reasons": reasons}
    strict = _forecast("g1", 0.81)
    strict.calibrated_probability = 0.81
    strict.eligibility = {"acca_eligible": True, "reasons": []}

    assert build_accas([rejected, strict], legs=2, limit=1, allow_provisional=True) == []


def test_bookmaker_price_now_breaks_acca_ties_by_configuration():
    """Reversal, operator decision 2026-11-24: price is part of the ranking.

    The previous rule was "price is payout evidence, never a ranking signal",
    under which three equally-probable legs always produced the *shortest*
    priced pair. That is exactly how the 2026-11-24 NCAA_M card assembled
    @1.003 tickets, so the ticket ranking is now a configurable blend
    (``ticketRankingPriceWeight``). At equal probability the better-priced leg
    must win the tie; at weight 0.0 the old behaviour is reproducible.
    """

    import forecasting.accas as accas_module

    def build(weight):
        forecasts = []
        for game_id, price in (("g0", 2.0), ("g1", 2.4), ("g2", 2.8)):
            row = _forecast(game_id, 0.78)
            row.calibrated_probability = 0.78
            row.eligibility = {"acca_eligible": True}
            assert row.book is not None
            row.book.prices["home"] = price
            forecasts.append(row)
        original = accas_module.TICKET_RANKING_PRICE_WEIGHT
        accas_module.TICKET_RANKING_PRICE_WEIGHT = weight
        try:
            return build_accas(forecasts, legs=2, limit=1)
        finally:
            accas_module.TICKET_RANKING_PRICE_WEIGHT = original

    priced = build(0.15)
    assert len(priced) == 1
    assert [leg["game_id"] for leg in priced[0]["legs"]] == ["g2", "g1"]
    assert priced[0]["combined_decimal_odds"] == pytest.approx(2.8 * 2.4)

    # The retired behaviour is still reachable, which keeps the change auditable.
    probability_only = build(0.0)
    assert [leg["game_id"] for leg in probability_only[0]["legs"]] == ["g0", "g1"]
    assert probability_only[0]["combined_decimal_odds"] == pytest.approx(2.0 * 2.4)


def test_invalid_calibrated_probabilities_never_reach_acca_logarithms():
    valid = [_forecast("g0", 0.8), _forecast("g1", 0.7)]
    for row in valid:
        row.calibrated_probability = row.raw_probability
        row.eligibility = {"acca_eligible": True}
    invalid = _forecast("g2", 0.99)
    invalid.calibrated_probability = 0.0
    invalid.eligibility = {"acca_eligible": True}
    result = build_accas([*valid, invalid], legs=2, limit=1)
    assert len(result) == 1
    assert {leg["game_id"] for leg in result[0]["legs"]} == {"g0", "g1"}


def test_push_and_highest_quarter_tie_are_graded_explicitly():
    game = _game("result", datetime(2026, 1, 1, 22, tzinfo=UTC), True, 0)
    total = _forecast("result", 0.5)
    total.market = "total"
    total.period = "Q1"
    total.selection = "over"
    total.line = 50.0
    assert grade_forecast(total, game) == "push"

    highest = _forecast("result", 0.3)
    highest.market = "highest_quarter"
    highest.selection = "Q1"
    game.actual.away_quarters[0] = 28
    game.actual.away_quarters[1] = 29  # Q1 and Q2 both total 56.
    game.actual.away_final = sum(game.actual.away_quarters)
    assert grade_forecast(highest, game) == "win"


def test_euroleague_priced_paper_filter_requires_positive_ev_and_ten_past_roi_band_picks():
    as_of = "2026-02-10T00:00:00Z"
    candidate = _roi_forecast(
        "el-current",
        0.65,
        1.60,
        "win",
        scheduled_utc="2026-02-11T20:00:00Z",
    )
    candidate.league = League.EUROLEAGUE.value
    candidate.book = replace(candidate.book, observed_utc="2026-02-09T23:30:00Z")
    history = [
        _roi_forecast(f"el-history-{index}", 0.65, 1.60, "win")
        for index in range(10)
    ]
    for row in history:
        row.league = League.EUROLEAGUE.value

    qualifying, report = filter_paper_candidate_picks(
        [candidate],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=10,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
    )

    assert qualifying == [candidate]
    assert report["minimum_historical_pick_count_for_band"] == 10
    assert report["require_positive_expected_value"] is True
    assert report["require_point_in_time_price"] is True
    assert report["candidate_positive_expected_value_count"] == 1
    assert report["candidate_band_details"][candidate.forecast_id]["historical_pick_count"] == 10
    assert report["candidate_band_details"][candidate.forecast_id]["expected_value_per_unit"] == pytest.approx(0.04)
    assert report["candidate_band_details"][candidate.forecast_id]["qualifies"] is True

    low_edge = replace(candidate, calibrated_probability=0.62)
    filtered, low_edge_report = filter_paper_candidate_picks(
        [low_edge],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=10,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
    )
    assert filtered == []
    assert low_edge_report["candidate_pool_pick_count"] == 1
    assert low_edge_report["candidate_positive_expected_value_count"] == 0
    assert low_edge_report["status"] == "no_positive_expected_value_candidates"

    insufficient_history, thin_report = filter_paper_candidate_picks(
        [candidate],
        history[:9],
        as_of_utc=as_of,
        minimum_historical_picks_for_band=10,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
    )
    assert insufficient_history == []
    assert thin_report["candidate_band_details"][candidate.forecast_id]["historical_pick_count"] == 9
    assert thin_report["candidate_band_details"][candidate.forecast_id]["qualifies"] is False

    late_quote = replace(
        candidate,
        book=replace(candidate.book, observed_utc="2026-02-10T01:00:00Z"),
    )
    for invalid_quote in (
        late_quote,
        replace(candidate, book=replace(candidate.book, observed_utc=candidate.scheduled_utc)),
    ):
        filtered, late_quote_report = filter_paper_candidate_picks(
            [invalid_quote],
            history,
            as_of_utc=as_of,
            minimum_historical_picks_for_band=10,
            require_positive_expected_value=True,
            require_point_in_time_price=True,
        )
        assert filtered == []
        assert late_quote_report["candidate_pool_pick_count"] == 1
        assert late_quote_report["candidate_with_point_in_time_price_count"] == 0
        assert late_quote_report["status"] == "no_point_in_time_priced_candidates"


def test_euroleague_service_keeps_the_strict_named_book_lane_without_a_consensus_board():
    report = MarketForecastService(populated_store(), League.EUROLEAGUE).build_report(
        as_of_utc=iso(AS_OF)
    )
    lane = report["accas"]["paper_lane"]
    policy = report["accas"]["paper_pick_filter"]

    assert report["capabilities"]["league_operator_policy"] == "euroleague_strict_named_book_ticket_lane"
    assert lane["name"] == "EUROLEAGUE_STRICT_NAMED_BOOK_VALUE_TICKET_LANE"
    assert lane["requires_named_book_quote"] is True
    assert lane["requires_exact_selected_side_pre_tip_price"] is True
    assert lane["requires_positive_calibrated_expected_value"] is True
    assert lane["minimum_prior_settled_picks_in_matching_roi_band"] == 10
    assert policy["minimum_historical_pick_count_for_band"] == 10
    assert policy["require_positive_expected_value"] is True
    assert policy["require_point_in_time_price"] is True
    assert "consensus_paper_lane" not in report["accas"]
    assert report["execution"]["external_betting_writes"] is False
    assert report["forecast_count"] == 0


def test_service_generates_separate_forecasts_from_every_visible_provider_prediction():
    store = populated_store(finals=12, upcoming=1)
    store.upsert_prediction(
        Prediction(
            game_id="g12",
            provider="alternate-provider",
            observed_utc=iso(AS_OF - timedelta(minutes=30)),
            model="alternate-model",
            model_version="alternate",
            prob_home=0.42,
            prob_away=0.58,
            expected_total=204.0,
            expected_margin=-3.0,
        )
    )
    store.upsert_prediction(
        Prediction(
            game_id="g12",
            provider="score-only-provider",
            observed_utc=iso(AS_OF - timedelta(minutes=20)),
            model="score-only-model",
            model_version="score-only",
            expected_total=198.5,
        )
    )

    report = service(store).build_report(as_of_utc=iso(AS_OF))
    current = [row for row in report["forecasts"] if row["game_id"] == "g12"]

    provider_sources = {
        row["model"] for row in current if row["market"] == "moneyline"
    }
    assert "provider:espn" in provider_sources
    assert "provider:alternate-provider" in provider_sources
    assert "provider:score-only-provider" not in provider_sources
    alternate_hybrid_rows = [
        row for row in current if row["model"].startswith("provider:alternate-provider+")
    ]
    assert alternate_hybrid_rows
    assert all(
        row["prediction"]["model"] == "alternate-model"
        and row["prediction"]["model_version"] == "alternate"
        for row in alternate_hybrid_rows
    )
    score_only_hybrids = [
        row for row in current if row["model"].startswith("provider:score-only-provider+")
    ]
    assert score_only_hybrids
    assert all(
        row["prediction"]["model"] == "score-only-model"
        for row in score_only_hybrids
    )
    assert report["execution"]["external_betting_writes"] is False


def test_calibration_twins_prefer_lower_brier_skill_among_sufficient_models():
    """Among walk-forward sufficient twins (n >= minimum_samples), lower Brier
    beats larger raw sample count so team_history_empirical (n=109, Brier 0.244)
    cannot suppress provider:espn (n=39, Brier 0.191), while calibrated models
    still beat thin provisional flukes (n=6, sufficient=False)."""

    espn = _roi_forecast("g1", 0.64, 1.85, "win", source="provider:espn")
    espn.calibration_version = "provider:espn-v1"
    espn.calibration = {"n": 39, "sufficient_for_accas": True, "brier_score": 0.191}
    espn.eligibility = {"acca_eligible": True, "reasons": [], "advisories": []}

    empirical = _roi_forecast("g1", 0.66, 1.85, "win", source="team_history_empirical")
    empirical.calibration_version = "team_history_empirical-v1"
    empirical.calibration = {"n": 109, "sufficient_for_accas": True, "brier_score": 0.244}
    empirical.eligibility = {"acca_eligible": True, "reasons": [], "advisories": []}

    provisional_fluke = _roi_forecast("g1", 0.70, 1.85, "win", source="provider:hardwood")
    provisional_fluke.calibration_version = "provider:hardwood-v1"
    provisional_fluke.calibration = {"n": 6, "sufficient_for_accas": False, "brier_score": 0.05}
    provisional_fluke.eligibility = {"acca_eligible": True, "reasons": [], "advisories": []}

    resolved = resolve_calibration_twins([empirical, provisional_fluke, espn])
    winners = [row for row in resolved if row.eligibility["acca_eligible"]]
    assert winners == [espn]
    assert "superseded_by_calibration_twin" in empirical.eligibility["reasons"]
    assert "superseded_by_calibration_twin" in provisional_fluke.eligibility["reasons"]
    assert empirical.eligibility["superseded_by_forecast_id"] == espn.forecast_id


def test_nba_paper_filter_enforces_calibrated_skill_brier_ev_and_skill_first_history():
    """NBA paper filtering excludes provisional segments (n<30) once calibrated
    segments exist, rejects walk-forward Brier >= 0.25 (coin-flip floor),
    preserves sharper model's ROI history over overconfident weak models, and
    requires >= 5 settled picks per ROI band + positive calibrated EV."""

    as_of = "2026-11-26T19:30:00Z"
    espn_cand = _roi_forecast(
        "g-live", 0.64, 1.85, "win", source="provider:espn", scheduled_utc="2026-11-26T20:00:00Z"
    )
    espn_cand.calibration = {"status": "calibrated", "n": 39, "sufficient_for_accas": True, "brier_score": 0.191}

    hardwood_cand = _roi_forecast(
        "g-hw", 0.62, 1.90, "win", market="total", selection="over", line=220.5,
        source="provider:hardwood+team_history_empirical", scheduled_utc="2026-11-26T20:00:00Z",
    )
    hardwood_cand.calibration = {"status": "provisional", "n": 3, "sufficient_for_accas": False, "brier_score": 0.15}

    weak_spread_cand = _roi_forecast(
        "g-sp", 0.65, 1.90, "win", market="spread", line=-6.5,
        source="team_history_empirical", scheduled_utc="2026-11-26T20:00:00Z",
    )
    weak_spread_cand.calibration = {"status": "calibrated", "n": 39, "sufficient_for_accas": True, "brier_score": 0.267}

    # Build 5 historical wins where an overconfident weaker model (p=0.68, Brier 0.244)
    # priced the exact same wager as provider:espn (p=0.64, Brier 0.191).
    # Skill-first deduplication must keep provider:espn's settled history intact.
    history = []
    for idx in range(5):
        h_espn = _roi_forecast(
            f"h-{idx}", 0.64, 1.85, "win", source="provider:espn", scheduled_utc=f"2026-11-{15 + idx:02d}T20:00:00Z"
        )
        h_espn.calibration = {"status": "calibrated", "n": 39, "sufficient_for_accas": True, "brier_score": 0.191}
        h_weak = _roi_forecast(
            f"h-{idx}", 0.68, 1.85, "win", source="team_history_empirical", scheduled_utc=f"2026-11-{15 + idx:02d}T20:00:00Z"
        )
        h_weak.calibration = {"status": "calibrated", "n": 109, "sufficient_for_accas": True, "brier_score": 0.244}
        history.extend([h_weak, h_espn])

    qualifying, summary = filter_paper_candidate_picks(
        [espn_cand, hardwood_cand, weak_spread_cand],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=5,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
        require_named_book_quote=True,
        require_calibrated_segment=True,
        maximum_segment_brier_score=0.25,
    )

    assert qualifying == [espn_cand]
    assert summary["excluded_uncalibrated_segment_count"] == 1
    assert summary["excluded_segment_brier_count"] == 1
    assert summary["candidate_band_details"][espn_cand.forecast_id]["historical_pick_count"] == 5

    # Only coin-flip-or-worse candidates -> explicit no_calibrated_skill_candidates status.
    none_skilled, skill_summary = filter_paper_candidate_picks(
        [weak_spread_cand],
        history,
        as_of_utc=as_of,
        maximum_segment_brier_score=0.25,
    )
    assert none_skilled == []
    assert skill_summary["status"] == "no_calibrated_skill_candidates"


def test_build_accas_forbids_opposing_game_sides_across_tickets_when_enabled():
    """NBA paper accas must never bet home ML on a game in Acca #1 and away
    spread/ML on the exact same game in Accas #2-#3."""

    g1_home_ml = _roi_forecast("g1", 0.64, 1.86, "win", market="moneyline", selection="home")
    g1_away_sp = _roi_forecast("g1", 0.63, 1.88, "win", market="spread", selection="away", line=-1.5)
    g1_away_ml = _roi_forecast("g1", 0.62, 2.05, "win", market="moneyline", selection="away")
    g1_home_sp = _roi_forecast("g1", 0.61, 1.90, "win", market="spread", selection="home", line=-1.5)
    g2_ml = _roi_forecast("g2", 0.65, 1.85, "win", market="moneyline", selection="home")
    g2_sp = _roi_forecast("g2", 0.60, 1.90, "win", market="spread", selection="home", line=-3.5)
    g3_ml = _roi_forecast("g3", 0.66, 1.85, "win", market="moneyline", selection="away")

    tickets = build_accas(
        [g1_home_ml, g1_away_sp, g1_away_ml, g1_home_sp, g2_ml, g2_sp, g3_ml],
        legs=2,
        limit=5,
        require_disjoint_legs=True,
        forbid_conflicting_game_sides=True,
    )
    assert len(tickets) >= 2
    g1_sides = {
        leg["selection"]
        for ticket in tickets
        for leg in ticket["legs"]
        if leg["game_id"] == "g1" and leg["market"] in {"moneyline", "spread"}
    }
    assert g1_sides == {"home"}


def test_nba_ncaa_m_ncaa_w_enforce_calibrated_value_lane_while_standard_lanes_do_not():
    nba_report = service(populated_store()).build_report(as_of_utc=iso(AS_OF), acca_legs=3, acca_limit=3)
    assert nba_report["capabilities"]["league_operator_policy"] == "nba_calibrated_value_ticket_lane"
    nba_lane = nba_report["accas"]["paper_lane"]
    assert nba_lane["name"] == "NBA_CALIBRATED_VALUE_TICKET_LANE"
    assert nba_lane["requires_calibrated_segment"] is True
    assert nba_lane["maximum_segment_brier_score"] == 0.25
    assert nba_lane["minimum_prior_settled_picks_in_matching_roi_band"] == 10
    assert nba_lane["minimum_adjusted_roi_for_band"] == 0.02
    assert nba_lane["roi_history_eligible_only"] is True
    assert nba_lane["roi_band_scope"] == ["league", "market", "period"]
    assert nba_lane["requires_positive_calibrated_expected_value"] is True
    assert nba_lane["min_leg_probability"] == 0.60
    assert nba_lane["min_leg_odds"] == 1.30
    assert nba_lane["forbids_conflicting_game_sides_across_accas"] is True
    assert nba_lane["forbids_alt_line_reuse_across_accas"] is True
    assert nba_lane["requires_model_beats_book_brier"] is True
    assert nba_lane["requires_book_brier_non_inferior"] is True
    assert nba_lane["min_book_brier_samples"] == 30
    assert nba_lane["min_book_brier_edge"] == 0.002
    assert nba_lane["requires_book_brier_se_margin"] is True
    assert nba_lane["book_brier_se_cap"] == 0.01
    assert nba_lane["excludes_away_back_to_back"] is True
    assert nba_lane["max_claimed_edge"] == 0.15
    assert nba_lane["edge_flag_threshold"] == 0.10
    assert nba_report["accas"]["paper_ticket_policy"]["ranking_metric"] == "kelly_log_growth"
    assert nba_report["accas"]["paper_ticket_policy"]["min_legs"] == 2
    assert nba_report["accas"]["paper_ticket_policy"]["max_legs"] == 3
    assert nba_report["accas"]["paper_ticket_policy"]["min_leg_odds"] == 1.30
    assert nba_report["accas"]["paper_ticket_policy"]["min_leg_probability"] == 0.60
    assert nba_report["accas"]["paper_ticket_policy"]["min_combined_odds"] is None
    assert nba_report["accas"]["paper_ticket_policy"]["max_combined_odds"] == 5.00

    for league, policy_slug, lane_name in (
        (League.WNBA, "wnba_calibrated_value_ticket_lane", "WNBA_CALIBRATED_VALUE_TICKET_LANE"),
        (League.NCAA_M, "ncaa_m_calibrated_value_ticket_lane", "NCAA_M_CALIBRATED_VALUE_TICKET_LANE"),
        (League.NCAA_W, "ncaa_w_calibrated_value_ticket_lane", "NCAA_W_CALIBRATED_VALUE_TICKET_LANE"),
    ):
        report = MarketForecastService(populated_store(), league).build_report(
            as_of_utc=iso(AS_OF)
        )
        assert report["capabilities"]["league_operator_policy"] == policy_slug
        lane = report["accas"]["paper_lane"]
        assert lane["name"] == lane_name
        assert lane["maximum_segment_brier_score"] == 0.25
        assert lane["requires_model_beats_book_brier"] is True
        assert lane["min_book_brier_samples"] == 30
        assert lane["min_book_brier_edge"] == 0.002
        assert lane["requires_book_brier_se_margin"] is True
        assert lane["excludes_away_back_to_back"] is True
        assert lane["minimum_prior_settled_picks_in_matching_roi_band"] == 10
        assert lane["minimum_adjusted_roi_for_band"] == 0.02
        assert lane["requires_positive_calibrated_expected_value"] is True
        assert lane["forbids_conflicting_game_sides_across_accas"] is True
        assert lane["forbids_alt_line_reuse_across_accas"] is True
        assert lane["max_claimed_edge"] == 0.15
        assert lane["edge_flag_threshold"] == 0.10
        assert (
            report["accas"]["paper_ticket_leg_reuse_policy"]
            == "no_reused_wager_selections_or_opposing_game_sides"
        )
        assert report["accas"]["paper_ticket_policy"]["ranking_metric"] == "kelly_log_growth"
        assert report["accas"]["paper_ticket_policy"]["min_combined_odds"] is None
        assert report["accas"]["paper_ticket_policy"]["max_combined_odds"] == 5.00

    standard_report = MarketForecastService(populated_store(), League.EUROCUP).build_report(
        as_of_utc=iso(AS_OF)
    )
    assert standard_report["capabilities"]["league_operator_policy"] == "standard_policy"
    assert standard_report["accas"]["paper_lane"] is None
    assert standard_report["accas"]["paper_pick_filter"]["minimum_historical_pick_count_for_band"] == 1
    assert standard_report["accas"]["paper_pick_filter"]["require_positive_expected_value"] is False
    assert standard_report["accas"]["paper_pick_filter"]["maximum_segment_brier_score"] is None


def test_history_dedup_uses_empirical_segment_brier_for_legacy_compacted_rows():
    """Legacy compacted settled-audit rows omit calibration.brier_score; the
    ROI filter still computes past-only empirical segment Brier so a sharper
    model (provider:espn) keeps its settled history over an overconfident twin."""

    from scripts.publish_localdata import _compact_frozen_forecast

    compacted = _compact_frozen_forecast(
        {
            "game_id": "g1",
            "league": "NBA",
            "scheduled_utc": "2026-11-25T20:00:00Z",
            "home": "Home",
            "away": "Away",
            "market": "moneyline",
            "period": "full_game",
            "selection": "home",
            "raw_probability": 0.64,
            "calibration": {
                "status": "calibrated",
                "n": 39,
                "minimum_samples": 30,
                "sufficient_for_accas": True,
                "brier_score": 0.191,
            },
        }
    )
    assert compacted["calibration"]["brier_score"] == 0.191

    as_of = "2026-11-26T19:30:00Z"
    espn_cand = _roi_forecast(
        "g-live", 0.64, 1.85, "win", source="provider:espn", scheduled_utc="2026-11-26T20:00:00Z"
    )
    espn_cand.calibration = {"status": "calibrated", "n": 39, "sufficient_for_accas": True, "brier_score": 0.191}

    history = []
    # 5 shared games (4W-1L): espn calibrated at 0.64 (Brier ~0.185), weak overconfident at 0.78 on loss + 0.68 on wins (worse Brier)
    # Plus 3 extra losses for weak model to push its empirical Brier clearly worse than espn's.
    for idx, outcome in enumerate(["win", "win", "win", "win", "loss"]):
        h_espn = _roi_forecast(
            f"shared-{idx}", 0.64, 1.85, outcome, source="provider:espn", scheduled_utc=f"2026-11-{15 + idx:02d}T20:00:00Z"
        )
        h_espn.calibration = {"status": "calibrated", "n": 39, "sufficient_for_accas": True}
        h_weak = _roi_forecast(
            f"shared-{idx}", 0.72, 1.85, outcome, source="team_history_empirical", scheduled_utc=f"2026-11-{15 + idx:02d}T20:00:00Z"
        )
        h_weak.calibration = {"status": "calibrated", "n": 109, "sufficient_for_accas": True}
        history.extend([h_weak, h_espn])
    for idx in range(3):
        h_weak_loss = _roi_forecast(
            f"weak-extra-{idx}", 0.72, 1.85, "loss", source="team_history_empirical", scheduled_utc=f"2026-11-{10 + idx:02d}T20:00:00Z"
        )
        h_weak_loss.calibration = {"status": "calibrated", "n": 109, "sufficient_for_accas": True}
        history.append(h_weak_loss)

    qualifying, summary = filter_paper_candidate_picks(
        [espn_cand],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=5,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
        require_named_book_quote=True,
        require_calibrated_segment=True,
        maximum_segment_brier_score=0.25,
    )
    assert qualifying == [espn_cand]
    assert summary["candidate_band_details"][espn_cand.forecast_id]["historical_pick_count"] == 5


def test_kelly_log_growth_formula_and_variable_2_to_3_leg_exact_optimum():
    from forecasting.accas import kelly_log_growth

    # Corrected Kelly g*(p, O) = p ln(pO) + (1-p) ln(O(1-p)/(O-1)):
    # At identical +5% EV, @1.30 dominates @3.00 by ~7x due to lower variance drag.
    g_short = kelly_log_growth(1.05 / 1.30, 1.30)
    g_long = kelly_log_growth(1.05 / 3.00, 3.00)
    assert g_short == pytest.approx(0.004346, abs=1e-5)
    assert g_long == pytest.approx(0.000620, abs=1e-5)
    assert g_short / g_long > 6.5
    assert kelly_log_growth(0.50, 2.00) == float("-inf")  # zero EV
    assert kelly_log_growth(0.45, 2.00) == float("-inf")  # negative EV

    # 5 games with varied odds & positive edges: verify exact Kelly 2-3 leg
    # selection inside [3.30, 5.00] matches brute-force enumeration and picks
    # the superior 3-leg ticket over 2-leg combinations.
    specs = [
        ("g1", 0.78, 1.40),  # +9.2% EV, short fav
        ("g2", 0.72, 1.50),  # +8.0% EV, short fav
        ("g3", 0.56, 1.92),  # +7.5% EV, even-ish
        ("g4", 0.54, 1.95),  # +5.3% EV
        ("g5", 0.42, 2.55),  # +7.1% EV, underdog
    ]
    rows = []
    for gid, p, o in specs:
        row = _roi_forecast(gid, p, o, None, scheduled_utc="2026-11-28T20:00:00Z")
        row.eligibility = {"acca_eligible": True, "reasons": []}
        rows.append(row)

    actual = build_accas(
        rows,
        min_legs=2,
        max_legs=3,
        limit=3,
        min_combined_odds=3.30,
        max_combined_odds=5.00,
        ranking_metric="kelly_log_growth",
    )
    brute = []
    for L in (2, 3):
        for comb in itertools.combinations(rows, L):
            odds = math.prod(r.decimal_price for r in comb)
            if not (3.30 <= odds <= 5.00):
                continue
            prob = math.prod(r.calibrated_probability for r in comb)
            g = kelly_log_growth(prob, odds)
            brute.append((g, prob, odds, comb))
    brute.sort(key=lambda item: (item[0], item[1]), reverse=True)

    assert len(actual) == 3
    assert actual[0]["leg_count"] == 3  # g1@1.40 + g2@1.50 + g3@1.92 = @4.032 beats all 2-legs
    assert actual[0]["ranking_metric"] == "kelly_log_growth"
    assert actual[0]["kelly_fraction"] > 0.0
    for ticket, (g, _, odds, _) in zip(actual, brute[:3]):
        assert ticket["ranking_score"] == pytest.approx(g, abs=1e-7)
        assert ticket["combined_decimal_odds"] == pytest.approx(odds, abs=1e-4)
        assert 3.30 <= ticket["combined_decimal_odds"] <= 5.00


def test_kelly_distinct_markets_prevent_starvation_and_forbid_alt_line_reuse():
    # Two games each have a heavy ML favourite (@1.35 * @1.40 = @1.89 < 3.30)
    # AND a total (@1.91 * @1.91 = @3.65 inside [3.30, 5.00]). Keeping distinct
    # markets per game avoids starvation while strictly prohibiting same-game legs.
    g1_ml = _roi_forecast("g1", 0.78, 1.35, None, market="moneyline", selection="home", scheduled_utc="2026-11-28T20:00:00Z")
    g2_ml = _roi_forecast("g2", 0.75, 1.40, None, market="moneyline", selection="home", scheduled_utc="2026-11-28T20:00:00Z")
    g1_tot_main = _roi_forecast("g1", 0.57, 1.91, None, market="total", selection="under", line=176.5, scheduled_utc="2026-11-28T20:00:00Z")
    g1_tot_alt = _roi_forecast("g1", 0.56, 1.92, None, market="total", selection="under", line=177.5, scheduled_utc="2026-11-28T20:00:00Z")
    g2_tot = _roi_forecast("g2", 0.57, 1.91, None, market="total", selection="under", line=142.5, scheduled_utc="2026-11-28T20:00:00Z")
    g3_tot = _roi_forecast("g3", 0.56, 1.91, None, market="total", selection="over", line=150.5, scheduled_utc="2026-11-28T20:00:00Z")
    for r in (g1_ml, g2_ml, g1_tot_main, g1_tot_alt, g2_tot, g3_tot):
        r.eligibility = {"acca_eligible": True, "reasons": []}

    tickets = build_accas(
        [g1_ml, g2_ml, g1_tot_main, g1_tot_alt, g2_tot, g3_tot],
        min_legs=2,
        max_legs=3,
        limit=3,
        require_disjoint_legs=True,
        forbid_alt_line_reuse=True,
        min_combined_odds=3.30,
        max_combined_odds=5.00,
        ranking_metric="kelly_log_growth",
    )
    assert len(tickets) >= 1
    # Verify g1 TOTAL under cannot appear in two tickets via 176.5 and 177.5 alt lines.
    g1_total_uses = [
        (t["rank"], leg["line"])
        for t in tickets
        for leg in t["legs"]
        if leg["game_id"] == "g1" and leg["market"] == "total" and leg["selection"] == "under"
    ]
    assert len(g1_total_uses) <= 1
    # Same-game legs strictly prohibited inside every ticket.
    for t in tickets:
        assert len({leg["game_id"] for leg in t["legs"]}) == len(t["legs"])


def test_option_a_edge_tripwire_flags_above_15pct_and_caps_above_40pct():
    as_of = "2026-11-28T19:30:00Z"
    # +9.2% EV (clean), +21.6% EV (passes with audit flag), +56.0% EV (hard-capped).
    clean = _roi_forecast("g1", 0.56, 1.95, None, scheduled_utc="2026-11-28T20:00:00Z")
    flagged = _roi_forecast("g2", 0.64, 1.90, None, scheduled_utc="2026-11-28T20:00:00Z")
    broken = _roi_forecast("g3", 0.80, 1.95, None, scheduled_utc="2026-11-28T20:00:00Z")
    for r in (clean, flagged, broken):
        r.eligibility = {"acca_eligible": True, "reasons": []}
        r.calibration = {"status": "calibrated", "n": 40, "sufficient_for_accas": True, "brier_score": 0.19}

    qualifying, summary = filter_paper_candidate_picks(
        [clean, flagged, broken],
        [],
        as_of_utc=as_of,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
        require_named_book_quote=True,
        require_calibrated_segment=True,
        maximum_segment_brier_score=0.25,
        max_claimed_edge=0.40,
        edge_flag_threshold=0.15,
    )
    assert {row.game_id for row in qualifying} == {"g1", "g2"}
    assert summary["excluded_implausible_edge_count"] == 1
    assert summary["flagged_implausible_edge_count"] == 1
    assert summary["candidate_band_details"][clean.forecast_id]["edge_implausible"] is False
    assert summary["candidate_band_details"][flagged.forecast_id]["edge_implausible"] is True

    accas = build_accas(
        qualifying,
        min_legs=2,
        max_legs=3,
        limit=3,
        min_combined_odds=3.30,
        max_combined_odds=5.00,
        ranking_metric="kelly_log_growth",
        max_claimed_edge=0.40,
        edge_flag_threshold=0.15,
    )
    assert len(accas) == 1
    assert accas[0]["edge_implausible"] is True
    assert accas[0]["edge_implausible_leg_count"] == 1
    by_gid = {leg["game_id"]: leg for leg in accas[0]["legs"]}
    assert by_gid["g1"]["edge_implausible"] is False
    assert by_gid["g2"]["edge_implausible"] is True


def test_historical_roi_band_deduplicates_alternate_lines_per_game():
    as_of = "2026-11-28T19:30:00Z"
    cand = _roi_forecast("g-live", 0.58, 1.91, None, market="total", selection="under", line=150.5, scheduled_utc="2026-11-28T20:00:00Z")
    cand.eligibility = {"acca_eligible": True, "reasons": []}
    cand.calibration = {"status": "calibrated", "n": 40, "sufficient_for_accas": True, "brier_score": 0.21}

    # One past game captured with 3 correlated alternate total lines (1 main + 2 alts):
    # must count as 1 unique historical pick, not 3!
    hist_main = _roi_forecast("g-past-1", 0.58, 1.91, "win", market="total", selection="under", line=145.5, scheduled_utc="2026-11-20T20:00:00Z")
    hist_alt1 = _roi_forecast("g-past-1", 0.58, 1.91, "win", market="total", selection="under", line=146.5, scheduled_utc="2026-11-20T20:00:00Z")
    hist_alt2 = _roi_forecast("g-past-1", 0.58, 1.91, "win", market="total", selection="under", line=147.5, scheduled_utc="2026-11-20T20:00:00Z")
    assert hist_alt1.book is not None and hist_alt2.book is not None
    hist_alt1.book = replace(hist_alt1.book, main_line=False)
    hist_alt2.book = replace(hist_alt2.book, main_line=False)

    qualifying, summary = filter_paper_candidate_picks(
        [cand],
        [hist_alt1, hist_main, hist_alt2],
        as_of_utc=as_of,
        minimum_historical_picks_for_band=2,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
    )
    assert summary["historical_unique_pick_count"] == 1
    assert summary["candidate_band_details"][cand.forecast_id]["historical_pick_count"] == 1
    assert qualifying == []  # 1 game with 3 alt lines cannot satisfy min_picks=2


def test_kelly_frontier_fixture_collision_never_masks_legal_third_leg():
    """A same-fixture higher-price/higher-prob leg must not raise the Pareto
    dominance threshold and hide a legal lower-price leg from another fixture."""
    f0 = _roi_forecast("G1", 0.78, 1.40, None, market="moneyline", selection="home", scheduled_utc="2026-11-28T20:00:00Z")
    f1 = _roi_forecast("G2", 0.72, 1.50, None, market="moneyline", selection="home", scheduled_utc="2026-11-28T20:00:00Z")
    f2 = _roi_forecast("G3", 0.60, 1.80, None, market="moneyline", selection="home", scheduled_utc="2026-11-28T20:00:00Z")
    # Same fixture G1 as f0, pricier & higher prob than f2: a naive monotonic
    # prev_greater chain pops f2 and selects inferior (f1, f2, f3) @4.995.
    f3 = _roi_forecast("G1", 0.61, 1.85, None, market="total", selection="under", line=145.5, scheduled_utc="2026-11-28T20:00:00Z")
    for row in (f0, f1, f2, f3):
        row.eligibility = {"acca_eligible": True, "reasons": []}

    accas = build_accas(
        [f0, f1, f2, f3],
        min_legs=2,
        max_legs=3,
        limit=3,
        require_disjoint_legs=True,
        min_combined_odds=3.30,
        max_combined_odds=5.00,
        ranking_metric="kelly_log_growth",
    )
    assert len(accas) == 1
    assert accas[0]["combined_decimal_odds"] == pytest.approx(3.78, abs=1e-4)
    assert accas[0]["ranking_score"] == pytest.approx(0.012800, abs=1e-5)
    assert {leg["game_id"] for leg in accas[0]["legs"]} == {"G1", "G2", "G3"}
    assert all(leg["market"] == "moneyline" for leg in accas[0]["legs"])


def test_kelly_frontier_upper_band_epsilon_rejection_does_not_mask_in_band_leg():
    """A leg inside _last_range's 1e-12 padding that exceeds max_combined_odds
    must not raise the dominance threshold and mask valid legs below 5.00."""
    f0 = _roi_forecast("G1", 0.78, 2.00, None, scheduled_utc="2026-11-28T20:00:00Z")
    # Combined odds 2.00 * 2.500000000001 = 5.000000000002 (> 5.00, within 1e-12 pad)
    f_over = _roi_forecast("G2", 0.70, 2.500000000001, None, scheduled_utc="2026-11-28T20:00:00Z")
    f_valid = _roi_forecast("G3", 0.60, 2.45, None, scheduled_utc="2026-11-28T20:00:00Z")
    for row in (f0, f_over, f_valid):
        row.eligibility = {"acca_eligible": True, "reasons": []}

    accas = build_accas(
        [f0, f_over, f_valid],
        min_legs=2,
        max_legs=3,
        limit=3,
        require_disjoint_legs=True,
        min_combined_odds=3.30,
        max_combined_odds=5.00,
        ranking_metric="kelly_log_growth",
    )
    assert len(accas) == 1
    assert accas[0]["combined_decimal_odds"] == pytest.approx(4.90, abs=1e-4)
    assert {leg["game_id"] for leg in accas[0]["legs"]} == {"G1", "G3"}


def test_kelly_segment_tree_matches_brute_force_on_multimarket_boards():
    """Exactness parity over 60 multi-market boards (half correlated, half
    random), checking both require_disjoint_legs=True and non-disjoint top-3."""
    import random
    from forecasting.accas import kelly_log_growth

    for seed in range(60):
        rng = random.Random(seed)
        board = []
        for g in range(10):
            base_edge = rng.uniform(0.01, 0.16) if seed < 30 else None
            for mkt in ("moneyline", "spread", "total"):
                odds = round(rng.uniform(1.25, 2.95), 2)
                ev = (
                    max(0.005, base_edge + rng.uniform(-0.02, 0.02))
                    if base_edge is not None
                    else rng.uniform(0.005, 0.18)
                )
                prob = min(0.95, round((1.0 + ev) / odds, 4))
                sel = "home" if mkt != "total" else "under"
                line = None if mkt == "moneyline" else (-4.5 if mkt == "spread" else 145.5)
                row = _roi_forecast(
                    f"G{g:02d}",
                    prob,
                    odds,
                    None,
                    market=mkt,
                    selection=sel,
                    line=line,
                    scheduled_utc="2026-11-28T20:00:00Z",
                )
                row.eligibility = {"acca_eligible": True, "reasons": []}
                board.append(row)

        brute = []
        for leg_count in (2, 3):
            for comb in itertools.combinations(board, leg_count):
                if len({c.game_id for c in comb}) != leg_count:
                    continue
                comb_odds = math.prod(c.decimal_price for c in comb)
                if not (3.30 <= comb_odds <= 5.00):
                    continue
                comb_prob = math.prod(c.calibrated_probability for c in comb)
                g_val = kelly_log_growth(comb_prob, comb_odds)
                if math.isfinite(g_val):
                    brute.append((round(g_val, 8), round(comb_prob, 8)))
        brute.sort(reverse=True)

        got_nd = build_accas(
            board,
            min_legs=2,
            max_legs=3,
            limit=3,
            require_disjoint_legs=False,
            min_combined_odds=3.30,
            max_combined_odds=5.00,
            ranking_metric="kelly_log_growth",
        )
        got_d = build_accas(
            board,
            min_legs=2,
            max_legs=3,
            limit=3,
            require_disjoint_legs=True,
            min_combined_odds=3.30,
            max_combined_odds=5.00,
            ranking_metric="kelly_log_growth",
        )
        assert [
            (t["ranking_score"], t["estimated_joint_win_probability"]) for t in got_nd
        ] == brute[: len(got_nd)]
        if brute:
            assert (
                got_d[0]["ranking_score"],
                got_d[0]["estimated_joint_win_probability"],
            ) == brute[0]


def test_book_relative_brier_gate_blocks_worse_than_book_segments_and_deduplicates_alts():
    """Segments with >= min_book_brier_samples settled picks whose model Brier
    is worse than or equal to devigged book Brier are blocked even when their
    absolute Brier is < 0.25, while book-beating and cold segments pass."""
    as_of = "2026-11-28T19:30:00Z"

    # Candidate from noisy segment (team_history_empirical) vs sharper segment (provider:espn).
    cand_bad = _roi_forecast(
        "g-live-1", 0.56, 1.91, None, source="team_history_empirical", scheduled_utc="2026-11-28T20:00:00Z"
    )
    cand_bad.eligibility = {"acca_eligible": True, "reasons": []}
    cand_bad.calibration = {"status": "calibrated", "n": 40, "sufficient_for_accas": True, "brier_score": 0.21}

    cand_good = _roi_forecast(
        "g-live-2", 0.56, 1.91, None, source="provider:espn", scheduled_utc="2026-11-28T20:00:00Z"
    )
    cand_good.eligibility = {"acca_eligible": True, "reasons": []}
    cand_good.calibration = {"status": "calibrated", "n": 40, "sufficient_for_accas": True, "brier_score": 0.18}

    history = []
    # 30 settled games: outcomes win 18/30 (60%).
    # Book offers ~1.67 (implied ~0.60, Brier ~0.2400).
    # team_history_empirical predicts extreme 0.85 on wins AND 0.85 on losses -> Brier 0.3025 > book!
    # provider:espn predicts sharp 0.72 on wins, 0.38 on losses -> Brier 0.1052 < book!
    for idx in range(30):
        outcome = "win" if idx < 18 else "loss"
        sched = f"2026-11-{(idx % 20) + 1:02d}T20:00:00Z"
        bad_row = _roi_forecast(
            f"g-hist-{idx}",
            0.85,
            1.67,
            outcome,
            source="team_history_empirical",
            scheduled_utc=sched,
        )
        good_row = _roi_forecast(
            f"g-hist-{idx}",
            0.72 if outcome == "win" else 0.38,
            1.67,
            outcome,
            source="provider:espn",
            scheduled_utc=sched,
        )
        # Also attach a positive ROI band row so both segments would otherwise pass ROI gating.
        history.extend([bad_row, good_row])

    # Add 5 extra wins in the exact 0.50-0.60 / 1.80-2.00 candidate band for BOTH sources
    # on distinct games (still leaves team_history_empirical worse than book overall!).
    # Also attach 2 alternate lines on g-band-bad-0 to confirm alternate-line dedup in paired Brier.
    for idx in range(5):
        sched = f"2026-11-{20 + (idx % 5):02d}T20:00:00Z"
        history.append(
            _roi_forecast(
                f"g-band-bad-{idx}", 0.56, 1.91, "win", source="team_history_empirical", scheduled_utc=sched
            )
        )
        history.append(
            _roi_forecast(
                f"g-band-good-{idx}", 0.56, 1.91, "win", source="provider:espn", scheduled_utc=sched
            )
        )
    for alt_idx in range(2):
        alt_row = _roi_forecast(
            "g-band-bad-0", 0.56, 1.91, "win", source="team_history_empirical", scheduled_utc="2026-11-20T20:00:00Z"
        )
        assert alt_row.book is not None
        alt_row.book = replace(alt_row.book, main_line=False)
        history.append(alt_row)

    qualifying, summary = filter_paper_candidate_picks(
        [cand_bad, cand_good],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=1,
        require_positive_expected_value=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=30,
    )
    assert [row.game_id for row in qualifying] == ["g-live-2"]
    assert summary["excluded_worse_than_book_brier_count"] == 1
    assert summary["segment_book_brier"]["NBA:moneyline:full_game:team_history_empirical"]["n"] == 35
    assert summary["segment_book_brier"]["NBA:moneyline:full_game:team_history_empirical"]["beats_book"] is False
    assert summary["segment_book_brier"]["NBA:moneyline:full_game:provider:espn"]["n"] == 35
    assert summary["segment_book_brier"]["NBA:moneyline:full_game:provider:espn"]["beats_book"] is True

    # If min_book_brier_samples is raised above the segment's sample size (e.g. 50),
    # the cold-start exemption avoids blocking before enough evidence accrues.
    qualifying_cold, summary_cold = filter_paper_candidate_picks(
        [cand_bad],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=1,
        require_positive_expected_value=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=50,
    )
    assert [row.game_id for row in qualifying_cold] == ["g-live-1"]
    assert summary_cold["excluded_worse_than_book_brier_count"] == 0

    # When all candidates are blocked by worse-than-book Brier, status reports it clearly.
    qualifying_none, summary_none = filter_paper_candidate_picks(
        [cand_bad],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=1,
        require_positive_expected_value=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=30,
    )
    assert qualifying_none == []
    assert summary_none["status"] == "no_book_beating_segment_candidates"


def test_away_back_to_back_veto_and_micro_shock_edge_cap():
    """exclude_away_back_to_back vetoes away side markets (ML/spread) when
    away_back_to_back=True while sparing home picks, totals, and rested away
    picks; MAX_CLAIMED_EDGE=0.15 hard-caps >15% EV while EDGE_FLAG_THRESHOLD=0.10
    flags 10-15% EV legs."""
    from forecasting.accas import EDGE_FLAG_THRESHOLD, MAX_CLAIMED_EDGE

    assert MAX_CLAIMED_EDGE == 0.15
    assert EDGE_FLAG_THRESHOLD == 0.10

    as_of = "2026-11-28T19:30:00Z"
    away_b2b = _roi_forecast("g-b2b-away", 0.56, 1.91, None, selection="away", scheduled_utc="2026-11-28T20:00:00Z")
    away_b2b.venue_rest_evidence = {"away_back_to_back": True, "home_back_to_back": False}

    home_same_game = _roi_forecast("g-b2b-home", 0.56, 1.91, None, selection="home", scheduled_utc="2026-11-28T20:00:00Z")
    home_same_game.venue_rest_evidence = {"away_back_to_back": True, "home_back_to_back": False}

    total_same_game = _roi_forecast(
        "g-b2b-tot", 0.56, 1.91, None, market="total", selection="under", line=220.5, scheduled_utc="2026-11-28T20:00:00Z"
    )
    total_same_game.venue_rest_evidence = {"away_back_to_back": True, "home_back_to_back": False}

    rested_away = _roi_forecast("g-rested-away", 0.56, 1.91, None, selection="away", scheduled_utc="2026-11-28T20:00:00Z")
    rested_away.venue_rest_evidence = {"away_back_to_back": False, "home_back_to_back": False}

    shock_home = _roi_forecast("g-shock", 0.65, 1.91, None, selection="home", scheduled_utc="2026-11-28T20:00:00Z")  # +24.15% EV > 15%
    flagged_home = _roi_forecast("g-flag", 0.59, 1.91, None, selection="home", scheduled_utc="2026-11-28T20:00:00Z")  # +12.69% EV in (10%, 15%]

    qualifying, summary = filter_paper_candidate_picks(
        [away_b2b, home_same_game, total_same_game, rested_away, shock_home, flagged_home],
        [],
        as_of_utc=as_of,
        require_positive_expected_value=True,
        max_claimed_edge=MAX_CLAIMED_EDGE,
        edge_flag_threshold=EDGE_FLAG_THRESHOLD,
        exclude_away_back_to_back=True,
        admit_cold_start_bands=True,
    )
    ids = {row.game_id for row in qualifying}
    assert ids == {"g-b2b-home", "g-b2b-tot", "g-rested-away", "g-flag"}
    assert summary["excluded_away_back_to_back_count"] == 1
    assert summary["excluded_implausible_edge_count"] == 1
    assert summary["candidate_band_details"][flagged_home.forecast_id]["edge_implausible"] is True
    assert summary["candidate_band_details"][home_same_game.forecast_id]["edge_implausible"] is False

    # Neutral-site symmetry (P2-D5): nominal "away" on a true neutral site is not asymmetrically vetoed.
    neutral_away_b2b = _roi_forecast(
        "g-neutral-b2b", 0.56, 1.91, None, selection="away", scheduled_utc="2026-11-28T20:00:00Z"
    )
    neutral_away_b2b.venue_rest_evidence = {
        "away_back_to_back": True,
        "home_back_to_back": False,
        "neutral_site": True,
    }
    qual_n, sum_n = filter_paper_candidate_picks(
        [neutral_away_b2b],
        [],
        as_of_utc=as_of,
        require_positive_expected_value=True,
        exclude_away_back_to_back=True,
        admit_cold_start_bands=True,
    )
    assert [row.game_id for row in qual_n] == ["g-neutral-b2b"]
    assert sum_n["excluded_away_back_to_back_count"] == 0


def test_devig_book_probability_and_mismatched_quote_fallback():
    """Directly exercises 2-way and 3-way multiplicative devigging and verifies
    that a stale/mismatched selected price falls back to 1/price instead of
    devigging against a different book vintage (accas + operator parity)."""
    from forecasting.accas import _implied_book_probability
    from forecasting.operator import _leg_book_implied_probability

    # 1. 2-way symmetric devig: {home: 1.91, away: 1.91} -> 0.50 (not 1/1.91 = 0.5236).
    f_2way = _roi_forecast("g-2w", 0.55, 1.91, "win", selection="home")
    assert f_2way.book is not None
    f_2way.book = replace(f_2way.book, prices={"home": 1.91, "away": 1.91})
    assert _implied_book_probability(f_2way) == pytest.approx(0.5, abs=1e-9)

    # 2. 2-way asymmetric devig: {home: 1.80, away: 2.10}.
    f_asym = _roi_forecast("g-asym", 0.58, 1.80, "win", selection="home")
    assert f_asym.book is not None
    f_asym.book = replace(f_asym.book, prices={"home": 1.80, "away": 2.10})
    expected_asym = (1.0 / 1.80) / (1.0 / 1.80 + 1.0 / 2.10)
    assert _implied_book_probability(f_asym) == pytest.approx(expected_asym, abs=1e-9)

    # 3. 3-way devig: {home: 2.00, draw: 3.50, away: 3.50}.
    f_3way = _roi_forecast("g-3w", 0.50, 2.00, "win", selection="home")
    assert f_3way.book is not None
    f_3way.book = replace(f_3way.book, prices={"home": 2.00, "draw": 3.50, "away": 3.50})
    expected_3way = (1.0 / 2.00) / (1.0 / 2.00 + 1.0 / 3.50 + 1.0 / 3.50)
    assert _implied_book_probability(f_3way) == pytest.approx(expected_3way, abs=1e-9)

    # 4. Operator helper parity on BOTH full ("prices") and compacted ("side_prices") schemas.
    leg_full = {
        "selection": "home",
        "selected_decimal_price": 1.80,
        "book": {"prices": {"home": 1.80, "away": 2.10}},
    }
    leg_compact = {
        "selection": "home",
        "book": {
            "selected_decimal_price": 1.80,
            "side_prices": {"home": 1.80, "away": 2.10},
        },
    }
    assert _leg_book_implied_probability(leg_full) == pytest.approx(expected_asym, abs=1e-9)
    assert _leg_book_implied_probability(leg_compact) == pytest.approx(expected_asym, abs=1e-9)

    # 5. Stale/mismatched quote fallback (P2-D3): selected_price=1.50 against {home: 1.80, away: 2.05}
    # must fall back to 1/1.50 rather than dividing 1/1.50 by (1/1.80 + 1/2.05).
    leg_stale = {
        "selection": "home",
        "selected_decimal_price": 1.50,
        "book": {"side_prices": {"home": 1.80, "away": 2.05}},
    }
    assert _leg_book_implied_probability(leg_stale) == pytest.approx(1.0 / 1.50, abs=1e-9)


def test_paired_book_brier_alt_dedup_prefers_latest_observed_and_isolates_calibration_versions():
    """Verifies P2-D2 (alt-line dedup prefers main_line=True then latest observed_utc
    deterministically regardless of input order) and P2-D4 (pre-upgrade bad picks
    under an old calibration_version do not poison a newly fingerprinted cohort)."""
    as_of = "2026-11-28T19:30:00Z"

    # P2-D2: Two non-main alt lines on the same game with different observed_utc and prices.
    early = _roi_forecast("g-alt", 0.60, 2.10, "win", scheduled_utc="2026-11-20T20:00:00Z")
    assert early.book is not None
    early.book = replace(
        early.book, main_line=False, observed_utc="2026-11-20T10:00:00Z", prices={"home": 2.10, "away": 1.75}
    )
    late = _roi_forecast("g-alt", 0.60, 1.80, "win", scheduled_utc="2026-11-20T20:00:00Z")
    assert late.book is not None
    late.book = replace(
        late.book, main_line=False, observed_utc="2026-11-20T18:00:00Z", prices={"home": 1.80, "away": 2.10}
    )
    cand = _roi_forecast("g-c", 0.58, 1.91, None, scheduled_utc="2026-11-28T20:00:00Z")

    _, sum_el = filter_paper_candidate_picks([cand], [early, late], as_of_utc=as_of)
    _, sum_le = filter_paper_candidate_picks([cand], [late, early], as_of_utc=as_of)
    expected_late_book_p = (1.0 / 1.80) / (1.0 / 1.80 + 1.0 / 2.10)
    expected_late_brier = round((expected_late_book_p - 1.0) ** 2, 6)
    assert sum_el["segment_book_brier"] == sum_le["segment_book_brier"]
    key = next(iter(sum_el["segment_book_brier"]))
    assert sum_el["segment_book_brier"][key]["n"] == 1
    assert sum_el["segment_book_brier"][key]["book_brier"] == pytest.approx(expected_late_brier, abs=1e-6)

    # P2-D4: 30 bad settled picks under old fingerprint must block old-fingerprint candidate
    # but MUST NOT poison a newly fingerprinted cohort (6a5ed3fd2045).
    old_ver = "team_history_empirical-cb419eb48826"
    new_ver = "team_history_empirical-6a5ed3fd2045"
    history = []
    for idx in range(30):
        outcome = "win" if idx < 18 else "loss"
        row = _roi_forecast(
            f"g-old-{idx}",
            0.88,
            1.67,
            outcome,
            source="team_history_empirical",
            scheduled_utc=f"2026-11-{(idx % 20) + 1:02d}T20:00:00Z",
        )
        row.calibration_version = old_ver
        history.append(row)
    # Give both candidates a positive matching ROI band history so only the book-Brier gate separates them.
    for idx in range(5):
        band_win = _roi_forecast(
            f"g-win-{idx}",
            0.56,
            1.91,
            "win",
            source="team_history_empirical",
            scheduled_utc=f"2026-11-{21 + idx:02d}T20:00:00Z",
        )
        band_win.calibration_version = old_ver
        history.append(band_win)

    cand_old = _roi_forecast(
        "g-live-old", 0.56, 1.91, None, source="team_history_empirical", scheduled_utc="2026-11-28T20:00:00Z"
    )
    cand_old.calibration_version = old_ver
    cand_new = _roi_forecast(
        "g-live-new", 0.56, 1.91, None, source="team_history_empirical", scheduled_utc="2026-11-28T20:00:00Z"
    )
    cand_new.calibration_version = new_ver

    qual, summary = filter_paper_candidate_picks(
        [cand_old, cand_new],
        history,
        as_of_utc=as_of,
        minimum_historical_picks_for_band=1,
        require_positive_expected_value=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=30,
    )
    assert [row.game_id for row in qual] == ["g-live-new"]
    assert summary["excluded_worse_than_book_brier_count"] == 1
    assert f"NBA:moneyline:full_game:team_history_empirical:{old_ver}" in summary["segment_book_brier"]


def test_paired_book_brier_twin_ranking_prefers_calibrated_market_beating_segment():
    """Patch 2: paired calibrated Book-Brier (deduped, SE-margined) outranks non-beating twins."""
    from forecasting.harness import (
        CalibrationConfig,
        IncrementalProfileBuilder,
        TWIN_SUPERSEDED_REASON,
        apply_profiles,
        build_profiles,
    )

    cfg = CalibrationConfig(min_samples=30, use_platt=False)
    # History model segment (n=35 >= 30): raw_probability is slightly noisy,
    # calibrated_probability is sharp (0.85 on wins, 0.15 on losses), beating the
    # book quote (0.60 on wins, 0.40 on losses) by well over max(0.002, paired_se).
    hist_rows = []
    for idx in range(35):
        won = idx < 28
        row = _roi_forecast(
            f"g-pair-{idx}",
            0.70 if won else 0.30,
            1.67 if won else 2.50,
            "win" if won else "loss",
            source="team_history_empirical",
            scheduled_utc=f"2026-11-{(idx % 15) + 10:02d}T20:00:00Z",
        )
        row.calibrated_probability = 0.85 if won else 0.15
        assert row.book is not None
        row.book = replace(
            row.book,
            main_line=True,
            observed_utc=f"2026-11-{(idx % 15) + 10:02d}T19:00:00Z",
            prices={"home": 1.67, "away": 2.50} if won else {"home": 2.50, "away": 1.67},
        )
        hist_rows.append(row)

    # Add a duplicate non-main quote for g-pair-0 with terrible odds that must be
    # ignored in favor of main_line=True.
    dup_non_main = _roi_forecast(
        "g-pair-0",
        0.70,
        1.05,
        "win",
        source="team_history_empirical",
        scheduled_utc="2026-11-10T20:00:00Z",
    )
    dup_non_main.calibrated_probability = 0.85
    assert dup_non_main.book is not None
    dup_non_main.book = replace(
        dup_non_main.book,
        main_line=False,
        observed_utc="2026-11-10T19:55:00Z",
        prices={"home": 1.05, "away": 12.0},
    )
    hist_rows.append(dup_non_main)

    # Provider twin (n=40): lower unpaired raw Brier (0.01) on unquoted/easy games,
    # EXCEPT its 35 paired book-quoted games do NOT beat the book (calibrated=0.52 vs book=0.60).
    espn_rows = []
    for idx in range(40):
        won = idx < 28
        row = _roi_forecast(
            f"g-espn-{idx}",
            0.90 if won else 0.10,
            1.67 if won else 2.50,
            "win" if won else "loss",
            source="provider:espn",
            scheduled_utc=f"2026-11-{(idx % 15) + 10:02d}T20:00:00Z",
        )
        row.calibrated_probability = 0.52 if won else 0.48
        assert row.book is not None
        if idx < 35:
            row.book = replace(
                row.book,
                main_line=True,
                observed_utc=f"2026-11-{(idx % 15) + 10:02d}T19:00:00Z",
                prices={"home": 1.67, "away": 2.50} if won else {"home": 2.50, "away": 1.67},
            )
        else:
            row.book = None
        espn_rows.append(row)

    all_history = [*hist_rows, *espn_rows]
    profiles = build_profiles(all_history, cfg)
    inc = IncrementalProfileBuilder(cfg)
    for row in all_history:
        inc.add(row)
    assert inc.profiles() == profiles

    hist_key = hist_rows[0].versioned_segment_key
    espn_key = espn_rows[0].versioned_segment_key
    hist_prof = profiles[hist_key]
    espn_prof = profiles[espn_key]
    assert hist_prof.paired_book_brier_n == 35
    assert hist_prof.paired_book_brier_beats_book is True
    assert espn_prof.paired_book_brier_n == 35
    assert espn_prof.paired_book_brier_beats_book is False
    # ESPN still has lower unpaired raw Brier overall, yet loses twin resolution
    # because only team_history_empirical beats the book on paired quotes!
    assert espn_prof.brier_score < hist_prof.brier_score

    live_hist = _roi_forecast(
        "g-live", 0.72, 1.91, None, source="team_history_empirical", scheduled_utc="2026-11-28T20:00:00Z"
    )
    live_espn = _roi_forecast(
        "g-live", 0.62, 1.91, None, source="provider:espn", scheduled_utc="2026-11-28T20:00:00Z"
    )
    resolved = apply_profiles([live_espn, live_hist], profiles, cfg)
    by_source = {row.source: row for row in resolved}
    assert by_source["team_history_empirical"].eligibility["acca_eligible"] is True
    assert TWIN_SUPERSEDED_REASON not in by_source["team_history_empirical"].eligibility["reasons"]
    assert by_source["provider:espn"].eligibility["acca_eligible"] is False
    assert TWIN_SUPERSEDED_REASON in by_source["provider:espn"].eligibility["reasons"]

    # Sub-30 paired sample (n=19 < 30) must NOT override lower unpaired Brier.
    small_hist_prof = build_profiles(hist_rows[:19], CalibrationConfig(min_samples=15, use_platt=False))
    small_espn_prof = build_profiles(espn_rows, CalibrationConfig(min_samples=15, use_platt=False))
    merged_small = {**small_hist_prof, **small_espn_prof}
    assert merged_small[hist_key].paired_book_brier_n == 19
    assert merged_small[hist_key].paired_book_brier_beats_book is True
    live_hist_2 = _roi_forecast(
        "g-live-2", 0.72, 1.91, None, source="team_history_empirical", scheduled_utc="2026-11-28T20:00:00Z"
    )
    live_espn_2 = _roi_forecast(
        "g-live-2", 0.62, 1.91, None, source="provider:espn", scheduled_utc="2026-11-28T20:00:00Z"
    )
    resolved_small = apply_profiles(
        [live_hist_2, live_espn_2],
        merged_small,
        CalibrationConfig(min_samples=15, use_platt=False),
    )
    by_source_small = {row.source: row for row in resolved_small}
    assert by_source_small["provider:espn"].eligibility["acca_eligible"] is True
    assert TWIN_SUPERSEDED_REASON in by_source_small["team_history_empirical"].eligibility["reasons"]

    # When average Brier improvement is positive (> 0.002) yet inside 1 paired SE,
    # paired_book_brier_beats_book must remain False.
    noisy_rows = []
    for idx in range(32):
        won = idx % 2 == 0
        row = _roi_forecast(
            f"g-noisy-{idx}",
            0.55,
            2.00,
            "win" if won else "loss",
            source="team_history_empirical",
            scheduled_utc=f"2026-11-{(idx % 15) + 10:02d}T20:00:00Z",
        )
        # Alternating over/under-confident calibrated predictions yield a small
        # positive mean Brier edge (~0.014 > 0.002) well inside 1 paired SE (~0.032).
        cal_by_mod = {0: 0.70, 1: 0.70, 2: 0.75, 3: 0.55}
        row.calibrated_probability = cal_by_mod[idx % 4]
        assert row.book is not None
        row.book = replace(row.book, main_line=True, prices={"home": 2.00, "away": 2.00})
        noisy_rows.append(row)
    noisy_prof = build_profiles(noisy_rows, cfg)[noisy_rows[0].versioned_segment_key]
    assert noisy_prof.paired_book_brier_n == 32
    assert noisy_prof.paired_book_brier_model is not None
    assert noisy_prof.paired_book_brier_book is not None
    assert noisy_prof.paired_book_brier_se is not None
    assert (
        0.002
        < (noisy_prof.paired_book_brier_book - noisy_prof.paired_book_brier_model)
        < noisy_prof.paired_book_brier_se
    )
    assert noisy_prof.paired_book_brier_beats_book is False


def test_r2_non_inferior_book_brier_prob_odds_floors_and_market_period_clean_history():
    from forecasting.accas import (
        BOOK_BRIER_NON_INFERIOR_SE_CAP,
        PAPER_MIN_LEG_ODDS,
        PAPER_MIN_LEG_PROBABILITY,
        filter_paper_candidate_picks,
        summarize_paired_book_brier,
    )

    # 1. Paired non-inferiority helper preserves strict beats_book while allowing
    #    coin-toss parity within max(min_edge, min(SE, se_cap)).
    near_parity = summarize_paired_book_brier(
        [(0.1831, 0.1815) for _ in range(300)] + [(0.1931, 0.1815) for _ in range(308)],
        min_edge=0.002,
        require_se_margin=True,
        se_cap=BOOK_BRIER_NON_INFERIOR_SE_CAP,
    )
    assert near_parity["beats_book"] is False
    assert near_parity["non_inferior_to_book"] is False
    # Exact NCAA_M ML delta (~0.0015 <= 0.002) is non-inferior even though beats_book=False.
    ncaa_parity = summarize_paired_book_brier(
        [(0.1830, 0.1815) for _ in range(608)],
        min_edge=0.002,
        require_se_margin=True,
        se_cap=BOOK_BRIER_NON_INFERIOR_SE_CAP,
    )
    assert ncaa_parity["beats_book"] is False
    assert ncaa_parity["non_inferior_to_book"] is True

    # Large-SE cap: SE=0.020 should be capped at 0.010, so delta=+0.015 fails.
    high_se_worse = summarize_paired_book_brier(
        [(0.30, 0.20) for _ in range(16)] + [(0.15, 0.22) for _ in range(16)],
        min_edge=0.002,
        require_se_margin=True,
        se_cap=BOOK_BRIER_NON_INFERIOR_SE_CAP,
    )
    assert high_se_worse["brier_delta_se"] > BOOK_BRIER_NON_INFERIOR_SE_CAP
    assert high_se_worse["non_inferior_to_book"] is False

    # 2. filter_paper_candidate_picks R2 rules:
    #    - roi_history_eligible_only excludes acca_eligible=False losing rows
    #    - roi_band_granularity='market_period' pools across sources & prob/odds bands
    #    - non_inferior allows delta=+0.0015 while still blocking genuinely worse segments
    #    - min_candidate_probability=0.60 and min_candidate_odds=1.30 record block reasons
    history = []
    paired_history = []
    for idx in range(10):
        # 10 clean historical ML picks across two sources (5 each, winning @1.90)
        src = "team_history_empirical" if idx % 2 == 0 else "provider:espn"
        hist_row = _roi_forecast(
            f"hist-clean-{idx}",
            0.64,
            1.90,
            "win" if idx < 8 else "loss",
            source=src,
            scheduled_utc=f"2026-11-{idx + 1:02d}T20:00:00Z",
        )
        history.append(hist_row)
    for idx in range(10):
        # 10 losing INELIGIBLE rows in the same (league, market, period) that would
        # drag ROI negative if roi_history_eligible_only=False.
        inelig_hist = _roi_forecast(
            f"hist-inelig-{idx}",
            0.40,
            2.10,
            "loss",
            source="team_history_empirical",
            scheduled_utc=f"2026-11-{idx + 1:02d}T21:00:00Z",
        )
        inelig_hist.eligibility = {"acca_eligible": False, "reasons": ["below_prob_floor"]}
        history.append(inelig_hist)

    for idx in range(32):
        # Paired history for team_history_empirical: exact tie/near-parity (delta ~ +0.001)
        p_row = _roi_forecast(
            f"paired-ok-{idx}",
            0.60,
            1.6667,
            "win" if idx % 5 != 0 else "loss",
            source="team_history_empirical",
            scheduled_utc=f"2026-11-{(idx % 20) + 1:02d}T19:00:00Z",
        )
        p_row.calibrated_probability = 0.601 if p_row.outcome == "loss" else 0.599
        assert p_row.book is not None
        p_row.book = replace(p_row.book, main_line=True, prices={"home": 1.6667, "away": 2.50})
        paired_history.append(p_row)

        # Paired history for provider:espn: much worse than book
        bad_row = _roi_forecast(
            f"paired-bad-{idx}",
            0.80,
            2.00,
            "loss" if idx % 2 == 0 else "win",
            source="provider:espn",
            scheduled_utc=f"2026-11-{(idx % 20) + 1:02d}T19:30:00Z",
        )
        assert bad_row.book is not None
        bad_row.book = replace(bad_row.book, main_line=True, prices={"home": 2.00, "away": 2.00})
        paired_history.append(bad_row)

    cand_pass = _roi_forecast(
        "cand-pass", 0.64, 1.70, None, source="team_history_empirical", scheduled_utc="2026-12-01T20:00:00Z"
    )
    cand_low_prob = _roi_forecast(
        "cand-low-p", 0.56, 1.95, None, source="team_history_empirical", scheduled_utc="2026-12-01T20:00:00Z"
    )
    cand_low_odds = _roi_forecast(
        "cand-low-o", 0.85, 1.22, None, source="team_history_empirical", scheduled_utc="2026-12-01T20:00:00Z"
    )
    cand_bad_brier = _roi_forecast(
        "cand-bad-brier", 0.65, 1.70, None, source="provider:espn", scheduled_utc="2026-12-01T20:00:00Z"
    )

    selected, summary = filter_paper_candidate_picks(
        [cand_pass, cand_low_prob, cand_low_odds, cand_bad_brier],
        history,
        as_of_utc="2026-12-01T19:30:00Z",
        paired_history=paired_history,
        minimum_historical_picks_for_band=10,
        minimum_adjusted_roi=0.02,
        roi_band_granularity="market_period",
        roi_history_eligible_only=True,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
        require_named_book_quote=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=30,
        min_book_brier_edge=0.002,
        require_book_brier_se_margin=True,
        allow_book_brier_non_inferior=True,
        book_brier_se_cap=BOOK_BRIER_NON_INFERIOR_SE_CAP,
        min_candidate_probability=PAPER_MIN_LEG_PROBABILITY,
        min_candidate_odds=PAPER_MIN_LEG_ODDS,
        max_claimed_edge=0.15,
    )
    assert [row.forecast_id for row in selected] == [cand_pass.forecast_id]
    assert summary["historical_unique_pick_count"] == 10
    block_reasons = summary["candidate_block_reasons"]
    assert block_reasons[cand_low_prob.forecast_id] == ["below_min_leg_probability"]
    assert block_reasons[cand_low_odds.forecast_id] == ["below_min_leg_odds"]
    assert block_reasons[cand_bad_brier.forecast_id] == ["worse_than_book_brier"]
    assert cand_pass.forecast_id not in block_reasons










def test_cba_is_the_only_lane_that_raises_the_shared_acca_cap():
    """CBA builds bigger paper accas; every other lane keeps the caller's cap.

    The evidence lives on ``CBA_MAX_ACCA_LEGS``: on the lane's 42 settled priced
    legs the per-leg return was +12.1 %, which a k-leg acca multiplies -- but
    only for legs the model priced above the book (+26.9 % per leg, n=19)
    rather than below it (-0.2 %, n=23). The cap only binds when a slate offers
    more than three priced qualifying legs, so a thin day still sizes to what
    the lane can price.
    """
    from forecasting.accas import CBA_MAX_ACCA_LEGS, PAPER_MAX_ACCA_LEGS
    from forecasting.service import _resolve_acca_legs
    from ingestion.models import League

    assert CBA_MAX_ACCA_LEGS == 5
    assert _resolve_acca_legs(League.CBA, PAPER_MAX_ACCA_LEGS) == CBA_MAX_ACCA_LEGS
    # An explicit smaller or larger request on the lane still means what it says.
    assert _resolve_acca_legs(League.CBA, 2) == 2
    assert _resolve_acca_legs(League.CBA, 6) == 6
    # No other lane moves.
    for league in (League.NBA, League.NCAA_M, League.EUROLEAGUE, League.ABA_LEAGUE):
        assert _resolve_acca_legs(league, PAPER_MAX_ACCA_LEGS) == PAPER_MAX_ACCA_LEGS


def test_p_floor_override_relaxes_only_its_own_cell():
    """Issue #331: the NCAA_W totals p-floor experiment.

    The override admits that cell's legs between the override floor and the
    global 0.60 floor; it does not leak to other markets or leagues, does not
    dip below the 0.50 band floor, and is echoed into the filter report so a
    frozen decision can say which legs the experiment admitted.
    """
    import pytest

    as_of = "2026-02-11T12:00:00Z"

    def _row(game_id, league, market, probability):
        row = _roi_forecast(
            game_id,
            probability,
            1.90,
            None,
            market=market,
            scheduled_utc="2026-02-11T20:00:00Z",
        )
        row.league = league
        return row

    candidates = [
        _row("w-total-55", "NCAA_W", "total", 0.55),
        _row("w-total-45", "NCAA_W", "total", 0.45),
        _row("w-total-65", "NCAA_W", "total", 0.65),
        _row("w-ml-55", "NCAA_W", "moneyline", 0.55),
        _row("nba-total-55", "NBA", "total", 0.55),
    ]
    overrides = {("NCAA_W", "total"): 0.50}
    filtered, quality = filter_paper_candidate_picks(
        candidates,
        as_of_utc=as_of,
        min_candidate_probability=0.60,
        min_candidate_probability_overrides=overrides,
    )
    assert {row.game_id for row in filtered} == {"w-total-55", "w-total-65"}
    assert quality["admitted_by_probability_override_count"] == 1
    assert quality["min_candidate_probability_overrides"] == {"NCAA_W|total": 0.50}

    # Without the override the 0.55 leg is excluded by the global floor.
    filtered, quality = filter_paper_candidate_picks(
        list(candidates), as_of_utc=as_of, min_candidate_probability=0.60
    )
    assert {row.game_id for row in filtered} == {"w-total-65"}
    assert quality["admitted_by_probability_override_count"] == 0

    # An override may never go below the lowest calibration band.
    with pytest.raises(ValueError, match="overrides floors"):
        filter_paper_candidate_picks(
            list(candidates),
            as_of_utc=as_of,
            min_candidate_probability=0.60,
            min_candidate_probability_overrides={("NCAA_W", "total"): 0.40},
        )
