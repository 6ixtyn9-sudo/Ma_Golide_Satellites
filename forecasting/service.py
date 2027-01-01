"""Warehouse-native walk-forward forecasts, calibration, and acca reports."""

from __future__ import annotations

from collections import Counter
from datetime import datetime, timedelta
import json
import os
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence
from zoneinfo import ZoneInfo

from ingestion.books import (
    BookConfig,
    select_moneyline_snapshots,
    select_spread_snapshots,
    select_total_snapshots,
)
from ingestion.identity import canonical_book_name, canonical_team_key, parse_utc
from ingestion.leagues import line_periods, supports_highest_quarter
from ingestion.models import (
    BookSnapshot,
    Game,
    GameStatus,
    League,
    Market,
    Period,
    Prediction,
)
from ingestion.predictions import DEFAULT_PROVIDER_ORDER

from .accas import (
    BOOK_BRIER_NON_INFERIOR_SE_CAP,
    EDGE_FLAG_THRESHOLD,
    MAX_CLAIMED_EDGE,
    MIN_TICKET_LEG_DECIMAL,
    CBA_MAX_ACCA_LEGS,
    PAPER_ACCA_LIMIT,
    PAPER_MAX_ACCA_LEGS,
    PAPER_MAX_COMBINED_ODDS,
    PAPER_MIN_ACCA_LEGS,
    PAPER_MIN_COMBINED_ODDS,
    PAPER_MIN_LEG_ODDS,
    PAPER_MIN_LEG_PROBABILITY,
    PAPER_MIN_LEG_PROBABILITY_OVERRIDES,
    RANKING_METRIC_BLEND,
    RANKING_METRIC_KELLY,
    build_accas,
    filter_paper_candidate_picks,
    is_provisional_sample_only,
    ticket_leg_pool,
)
from .context_adjustment import (
    ContextAdjustmentConfig,
    build_context_adjustment,
)
from .espn_context import build_espn_player_context, has_confirmed_out_injury
from .feature_manifest import build_feature_use_manifest
from .harness import (
    CalibrationConfig,
    IncrementalProfileBuilder,
    apply_profiles,
    build_profiles,
    calibration_population_diagnostics,
    probability_metrics,
)
from .model import ForecastConfig, HistoryModel, QUARTERS, league_forecast_config
from .shadow import (
    RecencyConfig,
    annotate_recency_profiles,
    build_recency_profiles,
    prequential_shadow_evaluation,
)
from .types import BookEvidence, Forecast, MODEL_VERSION, grade_forecast

_VENUE_REST_BACK_TO_BACK_MAX_HOURS = 26.0
_UNSET: Any = object()
_VENUE_REST_RELIST_SKIP_MAX_HOURS = 6.0
_REST_EXCLUDED_STATUSES = frozenset(
    {
        GameStatus.POSTPONED,
        GameStatus.CANCELLED,
        GameStatus.ABANDONED,
    }
)
#: Leagues with validated named-book pre-tip feeds governed by the strict
#: calibrated-skill (<0.25 Brier), positive-EV, 5-pick ROI band paper lane.
CALIBRATED_VALUE_PAPER_LEAGUES = frozenset(
    {League.NBA, League.WNBA, League.NCAA_M, League.NCAA_W}
)
#: All named-book value paper lanes that use the unified Kelly ticket policy
#: (Kelly g* ranking, variable 2-3 legs, limit 3, no combined-odds floor,
#: ceiling @5.00, EV > 10% audit flag, EV > 15% hard cap, no alt-line reuse).
STRICT_VALUE_TICKET_LEAGUES = CALIBRATED_VALUE_PAPER_LEAGUES | frozenset(
    {League.EUROLEAGUE}
)


def _extract_neutral_site(game: Game) -> tuple[Optional[bool], Optional[str]]:
    """Return tri-state ``(neutral_site, source)`` from provider evidence.

    Never defaults unknown/absent flags to ``False``. Checks ESPN scoreboard
    context first (``evidence["espn"]["scoreboard"]["neutral_site"]``), then
    BAL/top-level provider evidence (``evidence["neutral"]`` and
    ``evidence["neutral_site"]``).
    """
    evidence = game.evidence if isinstance(game.evidence, dict) else {}
    espn = evidence.get("espn")
    if isinstance(espn, dict):
        scoreboard = espn.get("scoreboard")
        if isinstance(scoreboard, dict):
            raw = scoreboard.get("neutral_site")
            if isinstance(raw, bool):
                return raw, "espn.scoreboard"
    raw_bal = evidence.get("neutral")
    if isinstance(raw_bal, bool):
        provider = evidence.get("provider")
        source = str(provider).strip() if isinstance(provider, str) and provider.strip() else "game.evidence"
        return raw_bal, source
    raw_direct = evidence.get("neutral_site")
    if isinstance(raw_direct, bool):
        provider = evidence.get("provider")
        source = str(provider).strip() if isinstance(provider, str) and provider.strip() else "game.evidence"
        return raw_direct, source
    return None, None


def _side_rest_evidence(
    team_name: str,
    game: Game,
    games: Sequence[Game],
    *,
    as_of_utc: str,
) -> Dict[str, Any]:
    """Find the most recent strictly prior eligible fixture for ``team_name``."""
    team_key = canonical_team_key(team_name)
    game_dt = parse_utc(game.scheduled_utc)
    as_of_dt = parse_utc(as_of_utc)
    best_game: Optional[Game] = None
    best_dt = None
    best_gap_hours: Optional[float] = None

    for prev in games:
        if prev.game_id == game.game_id:
            continue
        if prev.status in _REST_EXCLUDED_STATUSES:
            continue
        try:
            prev_dt = parse_utc(prev.scheduled_utc)
        except (TypeError, ValueError):
            continue
        if prev_dt >= game_dt or prev_dt > as_of_dt:
            continue
        gap_hours = (game_dt - prev_dt).total_seconds() / 3600.0
        if gap_hours <= _VENUE_REST_RELIST_SKIP_MAX_HOURS:
            # Skip re-listed / duplicate fixtures within 6 hours.
            continue
        if (
            canonical_team_key(prev.home_name) != team_key
            and canonical_team_key(prev.away_name) != team_key
        ):
            continue
        if best_dt is None or (prev_dt, prev.game_id) > (best_dt, best_game.game_id):
            best_dt = prev_dt
            best_game = prev
            best_gap_hours = gap_hours

    if best_game is None or best_gap_hours is None:
        return {
            "rest_hours": None,
            "back_to_back": None,
            "prev_fixture_id": None,
            "prev_fixture_date": None,
            "prev_source": None,
        }

    provider_names = sorted(
        str(name).strip()
        for name in (best_game.provider_ids or {})
        if isinstance(name, str) and name.strip()
    )
    if provider_names:
        prev_source = ",".join(provider_names)
    elif isinstance(best_game.evidence, dict) and isinstance(
        best_game.evidence.get("provider"), str
    ) and best_game.evidence["provider"].strip():
        prev_source = best_game.evidence["provider"].strip()
    else:
        prev_source = "store"

    return {
        "rest_hours": round(best_gap_hours, 2),
        "back_to_back": best_gap_hours < _VENUE_REST_BACK_TO_BACK_MAX_HOURS,
        "prev_fixture_id": best_game.game_id,
        "prev_fixture_date": best_game.scheduled_utc[:10],
        "prev_source": prev_source,
    }


def _venue_rest_evidence(
    game: Game,
    games: Sequence[Game],
    *,
    as_of_utc: str,
) -> Dict[str, Any]:
    """Capture observational venue and rest evidence at pick time."""
    neutral_site, neutral_source = _extract_neutral_site(game)
    home = _side_rest_evidence(game.home_name, game, games, as_of_utc=as_of_utc)
    away = _side_rest_evidence(game.away_name, game, games, as_of_utc=as_of_utc)
    rest_diff_hours: Optional[float] = None
    if home["rest_hours"] is not None and away["rest_hours"] is not None:
        rest_diff_hours = round(home["rest_hours"] - away["rest_hours"], 2)
    home_b2b = home["back_to_back"]
    away_b2b = away["back_to_back"]
    if home_b2b is True or away_b2b is True:
        any_b2b: Optional[bool] = True
    elif home_b2b is False and away_b2b is False:
        any_b2b = False
    else:
        any_b2b = None
    return {
        "neutral_site": neutral_site,
        "neutral_site_source": neutral_source,
        "home_rest_hours": home["rest_hours"],
        "away_rest_hours": away["rest_hours"],
        "rest_diff_hours": rest_diff_hours,
        "home_back_to_back": home_b2b,
        "away_back_to_back": away_b2b,
        "any_back_to_back": any_b2b,
        "home_prev_fixture_id": home["prev_fixture_id"],
        "home_prev_fixture_date": home["prev_fixture_date"],
        "home_prev_source": home["prev_source"],
        "away_prev_fixture_id": away["prev_fixture_id"],
        "away_prev_fixture_date": away["prev_fixture_date"],
        "away_prev_source": away["prev_source"],
        "definition": {
            "back_to_back_max_hours": _VENUE_REST_BACK_TO_BACK_MAX_HOURS,
            "relist_skip_max_hours": _VENUE_REST_RELIST_SKIP_MAX_HOURS,
        },
    }


def _book_key(book_name: str, provider: str) -> str:
    canonical = canonical_book_name(book_name)
    return canonical.casefold() if canonical else f"provider:{provider.strip().casefold()}"

def _resolve_acca_legs(league: League, acca_legs: int) -> int:
    """The acca size this lane asks for: CBA raises the shared cap, nothing else does.

    Only when the caller left the cap at its shared default, so an explicit
    ``--acca-legs`` on any lane still means what it says.
    """
    if league is League.CBA and int(acca_legs) == PAPER_MAX_ACCA_LEGS:
        return CBA_MAX_ACCA_LEGS
    return int(acca_legs)


class MarketForecastService:
    # Leagues whose ESPN evidence path can support the availability surface.
    _ESPN_CONTEXT_LEAGUES = frozenset(
        {League.NBA, League.WNBA, League.NCAA_M, League.NCAA_W}
    )
    def __init__(
        self,
        store,
        league: League,
        *,
        forecast_config: ForecastConfig | None = None,
        calibration_config: CalibrationConfig | None = None,
        book_config: BookConfig | None = None,
        provider_order: Sequence[str] = DEFAULT_PROVIDER_ORDER,
        paper_pick_history: Iterable[Forecast] | None = None,
        context_config: ContextAdjustmentConfig | None = None,
    ) -> None:
        self.store = store
        self.league = league
        self.forecast_config = forecast_config or league_forecast_config(league)
        self.calibration_config = calibration_config or CalibrationConfig()
        self.book_config = book_config or BookConfig()
        self.provider_order = tuple(provider_order)
        self.paper_pick_history = (
            None if paper_pick_history is None else list(paper_pick_history)
        )
        self.context_config = context_config or ContextAdjustmentConfig()
        self.model = HistoryModel(self.forecast_config, self.context_config)
        self.shadow_config = RecencyConfig(
            result_delay_hours=self.forecast_config.result_available_after_hours
        )

    def _predictions(
        self, game: Game, *, as_of_utc: str, historical: bool
    ) -> List[tuple[Prediction, bool]]:
        """Return each provider's latest admissible record, in stable order.

        Provider order controls display/ranking stability only; it must not
        suppress otherwise valid provider evidence from forecast generation.
        """
        tip = parse_utc(game.scheduled_utc)
        as_of = parse_utc(as_of_utc)
        by_provider: Dict[str, tuple[Prediction, bool]] = {}
        for prediction in self.store.get_predictions(game.game_id):
            if not prediction.pre_tip:
                continue
            # A provider contributes if it has a coherent moneyline pair or
            # at least one usable full-game expectation. Some feeds publish
            # only score/total/margin forecasts, which remain useful to line
            # markets even without a moneyline probability.
            has_moneyline_probabilities = (
                prediction.prob_home is not None and prediction.prob_away is not None
            )
            has_score_expectation = any(
                value is not None
                for value in (
                    prediction.expected_home_score,
                    prediction.expected_away_score,
                    prediction.expected_total,
                    prediction.expected_margin,
                )
            )
            if not has_moneyline_probabilities and not has_score_expectation:
                continue
            try:
                observed = parse_utc(prediction.observed_utc)
            except (TypeError, ValueError):
                continue
            if observed >= tip or observed > as_of:
                continue
            frozen = self.store.is_prediction_frozen(game.game_id, prediction.provider)
            if historical and not frozen:
                continue
            try:
                prediction.validate_orientation()
            except ValueError:
                continue
            previous = by_provider.get(prediction.provider)
            if previous is None or observed > parse_utc(previous[0].observed_utc):
                by_provider[prediction.provider] = (prediction, frozen)
        ordered = list(dict.fromkeys([*self.provider_order, *sorted(by_provider)]))
        return [by_provider[provider] for provider in ordered if provider in by_provider]

    def _prediction(
        self, game: Game, *, as_of_utc: str, historical: bool
    ) -> tuple[Optional[Prediction], bool]:
        """Backward-compatible highest-priority prediction accessor."""
        predictions = self._predictions(game, as_of_utc=as_of_utc, historical=historical)
        return predictions[0] if predictions else (None, False)

    #: Provider name carried by predictions this service derives from stored
    #: finals. It is deliberately not a network provider: nothing is fetched.
    HISTORY_MODEL_PROVIDER = "history_model"

    def history_prediction(
        self, game: Game, *, as_of_utc: str
    ) -> tuple[Optional[Prediction], Optional[str]]:
        """One empirical full-game moneyline from this league's stored finals.

        Returns ``(prediction, None)`` on success and ``(None, reason)`` when the
        model will not answer. The reason is a tag with the numbers behind it,
        never an empty dict, so a lane that cannot predict says *which*
        precondition is missing. No credential and no network call is involved.

        The candidate is complete by ``is_complete`` (probabilities, both
        expected scores and the total), because the model's expected margin and
        total are split into scores arithmetically rather than imported from a
        provider feed. It is a model expectation, never a bookmaker line.
        """

        games = self.store.list_games(league=self.league)
        finals = [
            candidate
            for candidate in games
            if candidate.actual is not None and candidate.actual.reconciles()[0]
        ]
        if not finals:
            return None, "no_reconciled_finals_in_store (finals_in_store=0)"

        history = self.model.available_history(
            games, scheduled_utc=game.scheduled_utc, as_of_utc=as_of_utc
        )
        if len(history) == 0:
            return None, (
                "no_history_before_tip "
                f"(finals_in_store={len(finals)}, available_before_tip=0)"
            )
        distribution = self.model.distribution(game, history, Period.FULL_GAME)
        if distribution is None:
            return None, (
                "model_declined_insufficient_history "
                f"(available_before_tip={len(history)}, "
                f"min_history_games={self.forecast_config.min_history_games}, "
                f"min_residual_games={self.forecast_config.min_residual_games})"
            )
        forecasts = self.model.period_winner(game, history, (), {}, period=Period.FULL_GAME)
        if not forecasts:
            return None, "model_declined_symmetric_probabilities"
        forecast = forecasts[0]
        probabilities = dict(forecast.alternative_probabilities or {})
        prob_home = probabilities.get("home")
        prob_away = probabilities.get("away")
        margin = forecast.expected_margin
        total = forecast.expected_total
        if prob_home is None or prob_away is None or margin is None or total is None:
            return None, "model_returned_an_incomplete_bundle"
        return (
            Prediction(
                game_id=game.game_id,
                provider=self.HISTORY_MODEL_PROVIDER,
                observed_utc=as_of_utc,
                model=MODEL_VERSION,
                model_version=forecast.calibration_version,
                produced_by="empirical_walk_forward_history",
                prob_home=float(prob_home),
                prob_away=float(prob_away),
                expected_home_score=(total + margin) / 2.0,
                expected_away_score=(total - margin) / 2.0,
                expected_total=float(total),
                expected_margin=float(margin),
                auxiliary_metrics={
                    "training_games": forecast.training_games,
                    "residual_games": forecast.residual_games,
                    "model_selection": forecast.selection,
                    "evidence": "stored_reconciled_finals",
                },
                pre_tip=True,
            ),
            None,
        )

    def pre_tip_prediction(self, game: Game, *, as_of_utc: str) -> Optional[Prediction]:
        """``history_prediction`` reduced to the prediction, for callers that
        only need the candidate. Use ``history_prediction`` to keep the reason."""

        return self.history_prediction(game, as_of_utc=as_of_utc)[0]

    @staticmethod
    def _book_snapshot_has_quote(snapshot: BookSnapshot) -> bool:
        if snapshot.market in {Market.SPREAD, Market.TOTAL}:
            if snapshot.line is None:
                return False
            prices = (
                (snapshot.home_price_decimal, snapshot.away_price_decimal)
                if snapshot.market is Market.SPREAD
                else (snapshot.over_price_decimal, snapshot.under_price_decimal)
            )
            return any(p is not None and p > 1.0 for p in prices)
        if snapshot.market is Market.MONEYLINE:
            return any(
                p is not None and p > 1.0
                for p in (
                    snapshot.home_price_decimal,
                    snapshot.away_price_decimal,
                    snapshot.draw_price_decimal,
                )
            )
        return True

    def _visible_snapshots(
        self, game: Game, *, as_of_utc: str, historical: bool
    ) -> List[BookSnapshot]:
        """Pre-match snapshots visible at ``as_of_utc`` under the book policy."""
        tip = parse_utc(game.scheduled_utc)
        as_of = parse_utc(as_of_utc)
        visible = []
        for snapshot in self.store.get_book_snapshots(game.game_id):
            if not snapshot.pre_match or not self.book_config.matches_source(snapshot):
                continue
            if self.book_config.prefer_main_line and not snapshot.main_line:
                continue
            observed = parse_utc(snapshot.observed_utc)
            if observed >= tip or observed > as_of:
                continue
            if historical and not self.store.is_book_snapshot_frozen(game.game_id, snapshot):
                continue
            visible.append(snapshot)
        return visible

    @classmethod
    def _latest_per_book(
        cls, visible: List[BookSnapshot], *, historical: bool
    ) -> List[BookSnapshot]:
        if not historical and visible:
            # Keep only the freshest usable capture per canonical sportsbook and
            # market/period so stale earlier-in-the-day quotes (e.g. 10:46Z
            # theoddsapi vs 21:45Z espn for DraftKings) cannot survive alongside
            # live moved lines as zombie candidates.
            latest_by_book: Dict[tuple[Market, Period, str], datetime] = {}
            for snapshot in visible:
                if not cls._book_snapshot_has_quote(snapshot):
                    continue
                group_key = (
                    snapshot.market,
                    snapshot.period,
                    _book_key(snapshot.book, snapshot.provider),
                )
                obs = parse_utc(snapshot.observed_utc)
                prev = latest_by_book.get(group_key)
                if prev is None or obs > prev:
                    latest_by_book[group_key] = obs
            filtered: List[BookSnapshot] = []
            for snapshot in visible:
                latest_obs = latest_by_book.get(
                    (
                        snapshot.market,
                        snapshot.period,
                        _book_key(snapshot.book, snapshot.provider),
                    )
                )
                if latest_obs is not None and parse_utc(snapshot.observed_utc) < latest_obs:
                    continue
                filtered.append(snapshot)
            visible = filtered
        return sorted(
            visible,
            key=lambda snapshot: (
                snapshot.market.value,
                snapshot.period.value,
                snapshot.provider,
                snapshot.book,
                parse_utc(snapshot.observed_utc),
            ),
        )

    def _books(self, game: Game, *, as_of_utc: str, historical: bool) -> List[BookSnapshot]:
        return self._latest_per_book(
            self._visible_snapshots(game, as_of_utc=as_of_utc, historical=historical),
            historical=historical,
        )

    def _earliest_quotes(
        self, visible: List[BookSnapshot]
    ) -> Dict[tuple[Market, Period, str], BookSnapshot]:
        """Earliest quoted capture per (market, period, canonical book): the open side of the line."""
        earliest: Dict[tuple[Market, Period, str], BookSnapshot] = {}
        for snapshot in visible:
            if not self._book_snapshot_has_quote(snapshot):
                continue
            if self.book_config.prefer_main_line and not snapshot.main_line:
                continue
            key = (snapshot.market, snapshot.period, _book_key(snapshot.book, snapshot.provider))
            current = earliest.get(key)
            if current is None or parse_utc(snapshot.observed_utc) < parse_utc(current.observed_utc):
                earliest[key] = snapshot
        return earliest

    @staticmethod
    def _attach_early_quotes(
        forecasts: List[Forecast], earliest: Dict[tuple[Market, Period, str], BookSnapshot]
    ) -> None:
        """Evidence only: carry each forecast's earliest two-sided quote beside the priced one."""
        for forecast in forecasts:
            book = forecast.book
            if book is None or not book.market or not book.period:
                continue
            early = earliest.get(
                (Market(book.market), Period(book.period), _book_key(book.book, book.provider))
            )
            if early is None or early.observed_utc == book.observed_utc:
                continue
            forecast.early_book = {
                "observed_utc": early.observed_utc,
                "line": early.line,
                "prices": BookEvidence.from_snapshot(early, frozen=False).prices,
            }

    def _context_adjustment(
        self, game: Game, finals: Sequence[Game], *, as_of_utc: str
    ):
        """Availability adjustment for one game, or None when evidence is absent.

        Built from the same candidate record the report publishes, so forecast
        metadata and the report's evidence block can never disagree. The
        candidate record itself stays report-only; only its bounded scale
        reaches the model, and only on the separate context surface.
        """
        if self.league not in self._ESPN_CONTEXT_LEAGUES:
            return None
        if not has_confirmed_out_injury(game, as_of_utc=as_of_utc):
            return None
        record = build_espn_player_context(
            game,
            finals,
            as_of_utc=as_of_utc,
            result_delay_hours=self.forecast_config.result_available_after_hours,
        )
        return build_context_adjustment(record, config=self.context_config)

    def _generate(
        self,
        game: Game,
        finals: Sequence[Game],
        *,
        as_of_utc: str,
        historical: bool,
    ) -> List[Forecast]:
        history = self.model.available_history(
            finals, scheduled_utc=game.scheduled_utc, as_of_utc=as_of_utc
        )
        predictions = self._predictions(game, as_of_utc=as_of_utc, historical=historical)
        visible = self._visible_snapshots(game, as_of_utc=as_of_utc, historical=historical)
        snapshots = self._latest_per_book(visible, historical=historical)
        context = self._context_adjustment(game, finals, as_of_utc=as_of_utc)
        frozen_books = {
            (
                f"{snapshot.provider}|{snapshot.book}|{snapshot.market.value}|"
                f"{snapshot.period.value}|pre"
            ): self.store.is_book_snapshot_frozen(game.game_id, snapshot)
            for snapshot in snapshots
        }
        forecasts: List[Forecast] = []
        full_game_moneyline_books = select_moneyline_snapshots(
            snapshots, self.book_config, Period.FULL_GAME
        )
        for prediction, prediction_frozen in predictions:
            if prediction.prob_home is None or prediction.prob_away is None:
                continue
            forecasts.extend(
                self.model.moneyline(
                    game,
                    prediction,
                    full_game_moneyline_books,
                    frozen_books,
                    prediction_frozen,
                )
            )
        # The provider forecast and the empirical-history forecast are separate
        # model surfaces. The latter can be reconstructed for every prior final
        # using only information available at that tip, so it earns a real
        # walk-forward calibration profile even when historical provider
        # predictions were never captured. Current exact book prices attach to
        # both surfaces; neither inherits the other's calibration history.
        full_game_spread_books = select_spread_snapshots(
            snapshots, self.book_config, Period.FULL_GAME
        )
        forecasts.extend(
            self.model.period_winner(
                game,
                history,
                full_game_moneyline_books,
                frozen_books,
                period=Period.FULL_GAME,
                anchor_books=full_game_spread_books,
            )
        )
        forecasts.extend(
            self.model.period_winner(
                game,
                history,
                select_moneyline_snapshots(snapshots, self.book_config, Period.H1),
                frozen_books,
            )
        )
        line_snapshots: List[BookSnapshot] = []
        for period in line_periods(game.league):
            line_snapshots.extend(select_total_snapshots(snapshots, self.book_config, period))
            line_snapshots.extend(select_spread_snapshots(snapshots, self.book_config, period))
        # Keep an empirical line forecast and add a provider-hybrid forecast for
        # every source that supplies score/margin/total expectations. Provider
        # evidence is evaluated in its own source/calibration segment; no
        # provider wins merely because it appears first in provider_order.
        forecasts.extend(
            self.model.lines(
                game,
                history,
                line_snapshots,
                frozen_books,
            )
        )
        if context is not None:
            # Availability surface: full-game moneyline and lines only,
            # empirical history only, its own source and calibration segment.
            # It never modifies base or provider forecasts.
            forecasts.extend(
                self.model.period_winner(
                    game,
                    history,
                    full_game_moneyline_books,
                    frozen_books,
                    period=Period.FULL_GAME,
                    context=context,
                    anchor_books=full_game_spread_books,
                )
            )
            full_game_line_snapshots = [
                snapshot for snapshot in line_snapshots if snapshot.period is Period.FULL_GAME
            ]
            if full_game_line_snapshots:
                forecasts.extend(
                    self.model.lines(
                        game,
                        history,
                        full_game_line_snapshots,
                        frozen_books,
                        context=context,
                    )
                )
        for prediction, prediction_frozen in predictions:
            if not any(
                value is not None
                for value in (
                    prediction.expected_total,
                    prediction.expected_margin,
                    (
                        prediction.expected_home_score
                        if prediction.expected_away_score is not None
                        else None
                    ),
                )
            ):
                continue
            forecasts.extend(
                self.model.lines(
                    game,
                    history,
                    line_snapshots,
                    frozen_books,
                    prediction,
                    prediction_frozen,
                )
            )
        if supports_highest_quarter(game.league):
            forecasts.extend(self.model.highest_quarter(game, history))
        self._attach_early_quotes(forecasts, self._earliest_quotes(visible))
        return sorted(
            forecasts,
            key=lambda forecast: (
                forecast.market,
                forecast.period,
                forecast.book.key if forecast.book else "",
                forecast.selection,
            ),
        )

    @staticmethod
    def _training_rows(forecasts: Iterable[Forecast]) -> List[Forecast]:
        """One book observation per game/model/market prevents book overweighting."""
        selected: Dict[tuple, Forecast] = {}
        for forecast in forecasts:
            key = (*forecast.market_key, forecast.source)
            current = selected.get(key)
            if current is None or (forecast.book.key if forecast.book else "") < (
                current.book.key if current.book else ""
            ):
                selected[key] = forecast
        return sorted(
            selected.values(),
            key=lambda forecast: (
                forecast.market,
                forecast.period,
                forecast.source,
                forecast.book.key if forecast.book else "",
            ),
        )

    def _available_records(self, records: Iterable[Forecast], as_of_utc: str) -> List[Forecast]:
        cutoff = parse_utc(as_of_utc) - timedelta(
            hours=self.forecast_config.result_available_after_hours
        )
        return [record for record in records if parse_utc(record.scheduled_utc) <= cutoff]

    def _empirical_lane_readiness(
        self,
        *,
        finals: Sequence[Game],
        upcoming: Sequence[Game],
        current: Sequence[Forecast],
        replay_records: Sequence[Forecast],
        profiles: Dict[tuple, Any],
    ) -> Optional[Dict[str, Any]]:
        """Expose unpriced empirical-lane evidence without changing forecasts.

        NBA G League has a valid schedule/result route but no validated
        pre-tip prediction or named-book contract. Its most useful operational
        signal is therefore whether retained reconciled finals have reached the
        existing history and prequential-calibration gates—not a fabricated
        accuracy, value, or ticket recommendation. Keep this separate from the
        generic walk-forward payload so operators do not mistake a visible
        watchlist card for a calibrated selection.
        """

        if self.league is not League.NBA_G_LEAGUE:
            return None
        empirical = [forecast for forecast in current if forecast.source == MODEL_VERSION]
        with_team_history = [
            forecast
            for forecast in empirical
            if (forecast.team_history or {}).get("sufficient_for_accas") is True
        ]
        calibrated = [
            forecast
            for forecast in empirical
            if forecast.calibration.get("status") == "calibrated"
        ]
        profile_n = {
            forecast.versioned_segment_key: profiles[forecast.versioned_segment_key].n
            for forecast in empirical
            if forecast.versioned_segment_key in profiles
        }
        first_forecast_floor = (
            self.forecast_config.min_history_games + self.forecast_config.min_residual_games
        )
        blockers: List[str] = []
        if len(finals) < first_forecast_floor:
            blockers.append("reconciled_final_history_below_empirical_baseline_and_residual_floor")
        if upcoming and not empirical:
            blockers.append("no_current_empirical_forecasts_generated")
        if empirical and len(with_team_history) < len(empirical):
            blockers.append("one_or_more_current_forecasts_lack_sufficient_team_history")
        if empirical and not calibrated:
            blockers.append("no_current_empirical_segment_has_sufficient_prequential_calibration")
        if not replay_records:
            blockers.append("no_graded_prequential_empirical_forecasts_yet")
        return {
            "status": "monitoring_only",
            "purpose": "empirical_evidence_readiness_not_accuracy_or_value_claim",
            "source_contract": "espn_date_bounded_schedule_and_reconciled_results_only",
            "model_change": "none_no_g_league_specific_override_without_walk_forward_evidence",
            "named_book_or_ticket_lane": "betexplorer_direct_fallback_when_response_has_named_book",
            "reconciled_finals_as_of": len(finals),
            "minimum_reconciled_finals_for_first_empirical_forecast": first_forecast_floor,
            "minimum_history_games": self.forecast_config.min_history_games,
            "minimum_residual_samples": self.forecast_config.min_residual_games,
            "required_effective_games_per_team": self.forecast_config.team_prior_games,
            "minimum_prequential_samples_per_exact_segment": self.calibration_config.min_samples,
            "upcoming_games": len(upcoming),
            "current_empirical_forecasts": len(empirical),
            "current_empirical_forecasts_with_sufficient_team_history": len(with_team_history),
            "current_empirical_forecasts_with_sufficient_calibration": len(calibrated),
            "graded_prequential_empirical_forecasts": len(replay_records),
            "current_segment_profile_n": {
                "|".join(key): profile_n[key] for key in sorted(profile_n)
            },
            "blockers": blockers,
            "metrics_location": "walk_forward.raw_metrics_and_prequential_calibrated_metrics",
        }

    def build_report(
        self,
        *,
        as_of_utc: str,
        date_yyyymmdd: Optional[str] = None,
        timezone_name: str = "UTC",
        acca_legs: int = PAPER_MAX_ACCA_LEGS,
        acca_limit: int = PAPER_ACCA_LIMIT,
        slate_window: Optional[Dict[str, Any]] = None,
        paper_min_legs: Any = _UNSET,
        paper_min_combined_odds: Any = _UNSET,
        paper_max_combined_odds: Any = _UNSET,
        paper_ranking_metric: Any = _UNSET,
        paper_max_claimed_edge: Any = _UNSET,
        paper_edge_flag_threshold: Any = _UNSET,
    ) -> Dict[str, Any]:
        as_of = parse_utc(as_of_utc)
        acca_legs = _resolve_acca_legs(self.league, acca_legs)
        games = self.store.list_games(league=self.league)
        finals = [
            game
            for game in games
            if game.status is GameStatus.FINAL
            and game.actual is not None
            and game.actual.reconciles()[0]
            and parse_utc(game.scheduled_utc) < as_of
        ]
        finals.sort(key=lambda game: (parse_utc(game.scheduled_utc), game.game_id))
        final_status_games = [game for game in games if game.status is GameStatus.FINAL]
        finals_without_actual = sum(game.actual is None for game in final_status_games)
        finals_with_unreconciled_actual = sum(
            game.actual is not None and not game.actual.reconciles()[0]
            for game in final_status_games
        )
        reconciled_finals_not_yet_past = sum(
            game.actual is not None
            and game.actual.reconciles()[0]
            and parse_utc(game.scheduled_utc) >= as_of
            for game in final_status_games
        )

        records: List[Forecast] = []
        records_with_time: List[tuple[datetime, Forecast]] = []
        prequential: List[Forecast] = []
        replay_generated_by_segment: Counter = Counter()
        replay_ungraded_by_segment: Counter = Counter()
        replay_graded_by_segment: Counter = Counter()
        replay_outcomes: Counter = Counter()
        finals_with_generated_forecasts = 0
        availability_delay = timedelta(hours=self.forecast_config.result_available_after_hours)
        profile_tracker = IncrementalProfileBuilder(self.calibration_config)
        avail_cursor = 0
        monotonic_records = True
        max_record_time: Optional[datetime] = None
        for game in finals:
            # Simulate a forecast at tip: later finals are excluded by the
            # availability cutoff, and all prediction/book evidence is frozen.
            generated = self._training_rows(
                self._generate(
                    game,
                    finals,
                    as_of_utc=game.scheduled_utc,
                    historical=True,
                )
            )
            if generated:
                finals_with_generated_forecasts += 1
            if monotonic_records:
                cutoff = parse_utc(game.scheduled_utc) - availability_delay
                while (
                    avail_cursor < len(records_with_time)
                    and records_with_time[avail_cursor][0] <= cutoff
                ):
                    profile_tracker.add(records_with_time[avail_cursor][1])
                    avail_cursor += 1
                profiles_lookup: Any = profile_tracker
            else:
                available = self._available_records(records, game.scheduled_utc)
                profiles_lookup = build_profiles(available, self.calibration_config)
            for forecast in generated:
                key = forecast.versioned_segment_key
                replay_generated_by_segment[key] += 1
                outcome = grade_forecast(forecast, game)
                if outcome is None:
                    replay_ungraded_by_segment[key] += 1
                    continue
                replay_graded_by_segment[key] += 1
                replay_outcomes[outcome] += 1
                forecast.outcome = outcome
                apply_profiles([forecast], profiles_lookup, self.calibration_config)
                prequential.append(forecast)
                records.append(forecast)
                rec_time = parse_utc(forecast.scheduled_utc)
                if max_record_time is not None and rec_time < max_record_time:
                    monotonic_records = False
                else:
                    max_record_time = rec_time
                records_with_time.append((rec_time, forecast))

        shadow_profiles = None
        previous_prequential_shadow = [
            dict(forecast.shadow_calibration) for forecast in prequential
        ]
        try:
            shadow_summary = prequential_shadow_evaluation(
                prequential,
                self.shadow_config,
                champion_config=self.calibration_config,
            )
            shadow_profiles = build_recency_profiles(
                records,
                self.shadow_config,
                as_of_utc=as_of_utc,
                champion_config=self.calibration_config,
            )
        except Exception as exc:
            # Shadow diagnostics are optional and must not make champion
            # forecasts or the usual report unavailable. The evaluator annotates
            # historical rows in place, so roll back partial annotations too.
            for forecast, previous in zip(prequential, previous_prequential_shadow):
                forecast.shadow_calibration = previous
            shadow_summary = {
                "status": "unavailable",
                "error_type": type(exc).__name__,
            }
        available_records = self._available_records(records, as_of_utc)
        current_profiles = build_profiles(available_records, self.calibration_config)
        calibration_population = calibration_population_diagnostics(
            available_records, self.calibration_config
        )
        upcoming = []
        preview_game_ids: set[str] = set()
        target_yyyymmdd = date_yyyymmdd.replace("-", "") if date_yyyymmdd else None
        window_yyyymmdd: Optional[set[str]] = None
        if slate_window is not None and target_yyyymmdd:
            window_yyyymmdd = {target_yyyymmdd}
            for item in slate_window.get("window_dates") or ():
                text = str(item).strip().replace("-", "")
                if text:
                    window_yyyymmdd.add(text)
            preview_raw = slate_window.get("preview_date")
            if isinstance(preview_raw, str) and preview_raw.strip():
                window_yyyymmdd.add(preview_raw.strip().replace("-", ""))
        service_dropped_beyond_window = 0
        service_dropped_past_target = 0
        for game in games:
            if game.status is not GameStatus.SCHEDULED:
                continue
            if parse_utc(game.scheduled_utc) <= as_of:
                continue
            if target_yyyymmdd:
                stamped = (
                    game.evidence.get("slate_date")
                    if isinstance(game.evidence, dict)
                    else None
                )
                if isinstance(stamped, str) and stamped.strip():
                    bucket_date = stamped.strip().replace("-", "")
                else:
                    bucket_date = (
                        parse_utc(game.scheduled_utc)
                        .astimezone(ZoneInfo(timezone_name))
                        .strftime("%Y%m%d")
                    )
                if window_yyyymmdd is not None:
                    if bucket_date not in window_yyyymmdd:
                        if bucket_date < target_yyyymmdd:
                            service_dropped_past_target += 1
                        else:
                            service_dropped_beyond_window += 1
                        continue
                    if bucket_date != target_yyyymmdd:
                        preview_game_ids.add(game.game_id)
                elif bucket_date != target_yyyymmdd:
                    continue
            upcoming.append(game)
        upcoming.sort(key=lambda game: (parse_utc(game.scheduled_utc), game.game_id))

        current: List[Forecast] = []
        uncovered: List[Dict[str, str]] = []
        for game in upcoming:
            generated = self._generate(game, finals, as_of_utc=as_of_utc, historical=False)
            if not generated:
                uncovered.append(
                    {
                        "game_id": game.game_id,
                        "reason": "insufficient_history_predictions_or_exact_book_facts",
                    }
                )
            else:
                venue_rest = _venue_rest_evidence(game, games, as_of_utc=as_of_utc)
                for forecast in generated:
                    forecast.venue_rest_evidence = dict(venue_rest)
            current.extend(generated)
        current = apply_profiles(current, current_profiles, self.calibration_config)
        espn_player_context_candidates: Dict[str, Dict[str, Any]] = {}
        if self.league in self._ESPN_CONTEXT_LEAGUES:
            for game in upcoming:
                espn_player_context_candidates[game.game_id] = build_espn_player_context(
                    game,
                    finals,
                    as_of_utc=as_of_utc,
                    result_delay_hours=self.forecast_config.result_available_after_hours,
                )
        if shadow_profiles is not None:
            previous_shadow = [dict(forecast.shadow_calibration) for forecast in current]
            try:
                current = annotate_recency_profiles(current, shadow_profiles, self.shadow_config)
            except Exception as exc:
                for forecast, previous in zip(current, previous_shadow):
                    forecast.shadow_calibration = previous
                shadow_summary = {
                    "status": "unavailable",
                    "error_type": type(exc).__name__,
                }

        current_by_segment = Counter(forecast.versioned_segment_key for forecast in current)
        current_no_history_by_segment = Counter(
            forecast.versioned_segment_key
            for forecast in current
            if forecast.calibration.get("status") == "no_history"
        )
        available_by_segment = Counter(
            forecast.versioned_segment_key for forecast in available_records
        )
        population_by_segment = {
            (
                row["league"],
                row["market"],
                row["period"],
                row["source"],
                row["calibration_version"],
            ): row
            for row in calibration_population["segments"]
        }
        diagnostic_segment_keys = (
            set(replay_generated_by_segment)
            | set(replay_graded_by_segment)
            | set(population_by_segment)
            | set(current_by_segment)
        )
        replay_diagnostic_segments = []
        for key in sorted(diagnostic_segment_keys):
            stage = population_by_segment.get(key, {})
            generated_count = replay_generated_by_segment[key]
            graded_count = replay_graded_by_segment[key]
            available_count = available_by_segment[key]
            deferred_count = max(0, graded_count - available_count)
            profile = current_profiles.get(key)
            profile_n = profile.n if profile is not None else 0
            profile_pool_n = stage.get("profile_pool_samples", 0)
            if profile_n:
                zero_n_reason = None
                sample_status = "sufficient" if profile.sufficient else "below_minimum"
            else:
                sample_status = "zero_n"
                if graded_count == 0 and generated_count:
                    zero_n_reason = "replayed_forecasts_not_gradeable"
                elif graded_count == 0:
                    zero_n_reason = "no_replayed_forecasts_for_segment"
                elif available_count == 0 and deferred_count:
                    zero_n_reason = "all_graded_forecasts_withheld_by_result_delay"
                elif (
                    available_count
                    and stage.get("excluded_before_epoch", 0) == available_count
                ):
                    zero_n_reason = "all_available_forecasts_precede_calibration_epoch"
                elif (
                    available_count
                    and stage.get("invalid_scheduled_times", 0) == available_count
                ):
                    zero_n_reason = "invalid_scheduled_times_excluded"
                elif (
                    stage.get("team_history_insufficient_records", 0)
                    and not stage.get("profile_pool_records", 0)
                ):
                    zero_n_reason = "team_history_insufficient_records_routed_to_diagnostics"
                elif not profile_pool_n and stage.get("profile_pool_pushes", 0):
                    zero_n_reason = "pushes_excluded_from_n"
                elif profile_pool_n:
                    zero_n_reason = "profile_missing_despite_eligible_samples"
                else:
                    zero_n_reason = "no_records_reached_calibration_profile_pool"

            replay_diagnostic_segments.append(
                {
                    "league": key[0],
                    "market": key[1],
                    "period": key[2],
                    "source": key[3],
                    "calibration_version": key[4],
                    "current_forecasts": current_by_segment[key],
                    "current_forecasts_no_history": current_no_history_by_segment[key],
                    "generated_replay_forecasts": generated_count,
                    "ungradeable_replay_forecasts": replay_ungraded_by_segment[key],
                    "graded_replay_forecasts": graded_count,
                    "withheld_by_result_delay": deferred_count,
                    "available_for_profile_filtering": available_count,
                    "invalid_scheduled_times": stage.get("invalid_scheduled_times", 0),
                    "excluded_before_epoch": stage.get("excluded_before_epoch", 0),
                    "epoch_eligible_records": stage.get("epoch_eligible_records", 0),
                    "team_history_insufficient_records": stage.get(
                        "team_history_insufficient_records", 0
                    ),
                    "team_history_insufficient_sample_n": stage.get(
                        "team_history_insufficient_samples", 0
                    ),
                    "team_history_insufficient_pushes": stage.get(
                        "team_history_insufficient_pushes", 0
                    ),
                    "profile_pool_records": stage.get("profile_pool_records", 0),
                    "profile_pool_pushes": stage.get("profile_pool_pushes", 0),
                    "profile_pool_n": profile_pool_n,
                    "profile_n": profile_n,
                    "diagnostic_profile_n": stage.get("team_history_insufficient_samples", 0),
                    "minimum_samples": self.calibration_config.min_samples,
                    "sample_status": sample_status,
                    "zero_n_reason": zero_n_reason,
                }
            )

        replay_diagnostics = {
            "finals": {
                "league_games": len(games),
                "final_status_games": len(final_status_games),
                "finals_without_actual": finals_without_actual,
                "finals_with_unreconciled_actual": finals_with_unreconciled_actual,
                "reconciled_finals_not_yet_past_as_of": reconciled_finals_not_yet_past,
                "historical_finals_replayed": len(finals),
            },
            "forecast_replay": {
                "historical_finals_with_generated_forecasts": finals_with_generated_forecasts,
                "historical_finals_without_generated_forecasts": (
                    len(finals) - finals_with_generated_forecasts
                ),
                "generated_forecasts": sum(replay_generated_by_segment.values()),
                "ungradeable_forecasts": sum(replay_ungraded_by_segment.values()),
                "graded_forecasts": len(records),
                "graded_outcomes": {
                    outcome: replay_outcomes[outcome] for outcome in ("win", "loss", "push")
                },
            },
            "result_availability": {
                "graded_forecasts": len(records),
                "withheld_by_result_delay": len(records) - len(available_records),
                "available_for_profile_filtering": len(available_records),
            },
            "calibration_population": {
                key: value
                for key, value in calibration_population.items()
                if key != "segments"
            },
            "segments": replay_diagnostic_segments,
        }
        # Preview fixtures are forecasted for the card only; they never enter
        # strict accas, paper single picks, or paper acca pools.
        ticket_eligible_current = [
            forecast for forecast in current if forecast.game_id not in preview_game_ids
        ]
        strict_accas = build_accas(ticket_eligible_current, legs=acca_legs, limit=acca_limit)
        paper_history = (
            available_records
            if self.paper_pick_history is None
            else self.paper_pick_history
        )
        paper_history_source = (
            "prequential_settled_individual_forecasts"
            if self.paper_pick_history is None
            else "settled_pick_audit"
        )
        strict_value_lane = self.league in STRICT_VALUE_TICKET_LEAGUES
        effective_max_claimed_edge = (
            (MAX_CLAIMED_EDGE if strict_value_lane else None)
            if paper_max_claimed_edge is _UNSET
            else paper_max_claimed_edge
        )
        effective_edge_flag_threshold = (
            (EDGE_FLAG_THRESHOLD if strict_value_lane else None)
            if paper_edge_flag_threshold is _UNSET
            else paper_edge_flag_threshold
        )
        if self.league is League.EUROLEAGUE:
            paper_lane_options = {
                "minimum_historical_picks_for_band": 10,
                "require_positive_expected_value": True,
                "require_point_in_time_price": True,
                # The lane's own declaration, made operative: `paper_lane` below
                # prints requires_named_book_quote / "aggregate consensus quotes
                # are excluded", and until this flag existed nothing read it, so
                # the strict lane priced tickets on consensus averages
                # (2026-11-25: 5 of 11 eligible rows, 4 of 4 strict accas).
                "require_named_book_quote": True,
                "max_claimed_edge": effective_max_claimed_edge,
                "edge_flag_threshold": effective_edge_flag_threshold,
            }
        elif self.league in CALIBRATED_VALUE_PAPER_LEAGUES:
            # Once NBA, WNBA, NCAA_M, or NCAA_W has walk-forward calibrated
            # (n >= minimum_samples) segments, keep provisional experimental
            # surfaces audit-only, reject calibrated segments whose walk-forward
            # Brier is no better than a 50/50 coin flip (>= 0.25), require
            # positive calibrated EV at exact pre-tip named-book quotes with R2
            # floors (p >= 60%, decimal odds >= 1.30), apply the edge tripwire
            # (10% audit flag / 15% EV hard cap), enforce paired Model-vs-Book
            # non-inferiority (n >= 30, model_brier - book_brier <= max(0.002,
            # min(SE, 0.01))) and road away-B2B veto, and require at least 10
            # prior eligible settled picks and >= +2% shrinkage-adjusted ROI in
            # the matching (league, market, period) ROI band.
            league_has_calibrated_candidates = any(
                (row.calibration or {}).get("sufficient_for_accas") is True
                for row in ticket_eligible_current
            )
            paper_lane_options = {
                "minimum_historical_picks_for_band": 10,
                "minimum_adjusted_roi": 0.02,
                "roi_band_granularity": "market_period",
                "roi_history_eligible_only": True,
                "require_positive_expected_value": True,
                "require_point_in_time_price": True,
                "require_named_book_quote": True,
                "require_calibrated_segment": league_has_calibrated_candidates,
                "maximum_segment_brier_score": 0.25,
                "require_model_beats_book_brier": True,
                "min_book_brier_samples": 30,
                "min_book_brier_edge": 0.002,
                "require_book_brier_se_margin": True,
                "allow_book_brier_non_inferior": True,
                "book_brier_se_cap": BOOK_BRIER_NON_INFERIOR_SE_CAP,
                "min_candidate_odds": PAPER_MIN_LEG_ODDS,
                "min_candidate_probability": PAPER_MIN_LEG_PROBABILITY,
                "min_candidate_probability_overrides": PAPER_MIN_LEG_PROBABILITY_OVERRIDES,
                "exclude_away_back_to_back": True,
                "max_claimed_edge": effective_max_claimed_edge,
                "edge_flag_threshold": effective_edge_flag_threshold,
            }
        else:
            # These source contracts have no validated named-book feed, so they
            # never inherit a priced-value paper lane from another league.
            paper_lane_options = {}
        paper_candidates, paper_pick_filter = filter_paper_candidate_picks(
            ticket_eligible_current,
            paper_history,
            as_of_utc=as_of_utc,
            history_source=paper_history_source,
            paired_history=(available_records if self.paper_pick_history is not None else ()),
            result_available_after_hours=self.forecast_config.result_available_after_hours,
            **paper_lane_options,
        )
        if (
            self.paper_pick_history is not None
            and paper_pick_filter["historical_unique_pick_count"] == 0
        ):
            # A valid but empty/unusable rolling audit can occur after a cold
            # cache start. Reuse the same past-only prequential forecasts that
            # calibration already replayed, rather than deadlocking the paper
            # ROI gate on an empty audit. The ROI filter still requires
            # settled outcomes and exact pre-tip prices, and current forecasts
            # retain all normal eligibility gates.
            paper_candidates, paper_pick_filter = filter_paper_candidate_picks(
                ticket_eligible_current,
                available_records,
                as_of_utc=as_of_utc,
                history_source="prequential_settled_individual_forecasts_cold_start_fallback",
                result_available_after_hours=self.forecast_config.result_available_after_hours,
                **paper_lane_options,
            )
            paper_pick_filter["history_fallback"] = {
                "used": True,
                "from": "settled_pick_audit",
                "reason": "no_usable_settled_individual_pick_history",
                "settled_audit_usable_pick_count": 0,
            }
        band_details_by_id = paper_pick_filter["candidate_band_details"]
        paper_single_picks = []
        for candidate in paper_candidates:
            single = candidate.to_dict()
            band = band_details_by_id.get(candidate.forecast_id)
            if band is not None:
                single["individual_pick_roi_band"] = dict(band)
                if "edge_implausible" in band:
                    single["edge_implausible"] = bool(band["edge_implausible"])
                if "expected_value_per_unit" in band:
                    single["claimed_edge"] = band["expected_value_per_unit"]
            paper_single_picks.append(single)

        qualified_game_count = len({candidate.game_id for candidate in paper_candidates})
        effective_min_leg_odds = (
            PAPER_MIN_LEG_ODDS
            if self.league in CALIBRATED_VALUE_PAPER_LEAGUES
            else MIN_TICKET_LEG_DECIMAL
        )
        effective_min_leg_probability = (
            PAPER_MIN_LEG_PROBABILITY
            if self.league in CALIBRATED_VALUE_PAPER_LEAGUES
            else None
        )
        # Why a ticket may be missing even when singles qualified: the acca
        # builder applies its own eligibility and price band on top of the ROI
        # filter, so the card must name that instead of blaming the acca step.
        acca_pool = ticket_leg_pool(
            paper_candidates,
            allow_provisional=not bool(paper_lane_options.get("require_calibrated_segment")),
            min_leg_odds=effective_min_leg_odds,
            min_leg_probability=effective_min_leg_probability,
        )
        acca_pool_ids = {row.forecast_id for row in acca_pool}
        acca_pool_games = len({row.game_id for row in acca_pool})
        acca_blockers: Counter = Counter()
        for candidate in paper_candidates:
            if candidate.forecast_id in acca_pool_ids:
                continue
            reasons = (candidate.eligibility or {}).get("reasons") or []
            for reason in reasons or ["not_acca_eligible"]:
                acca_blockers[str(reason)] += 1
        effective_paper_legs = min(acca_legs, qualified_game_count)
        effective_ranking_metric = (
            (RANKING_METRIC_KELLY if strict_value_lane else RANKING_METRIC_BLEND)
            if paper_ranking_metric is _UNSET
            else (paper_ranking_metric or RANKING_METRIC_BLEND)
        )
        effective_min_combined_odds = (
            (PAPER_MIN_COMBINED_ODDS if strict_value_lane else None)
            if paper_min_combined_odds is _UNSET
            else paper_min_combined_odds
        )
        effective_max_combined_odds = (
            (PAPER_MAX_COMBINED_ODDS if strict_value_lane else None)
            if paper_max_combined_odds is _UNSET
            else paper_max_combined_odds
        )
        resolved_min_legs_setting = (
            (PAPER_MIN_ACCA_LEGS if strict_value_lane else None)
            if paper_min_legs is _UNSET
            else paper_min_legs
        )
        effective_forbid_opposing = self.league in CALIBRATED_VALUE_PAPER_LEAGUES
        effective_forbid_alt_line_reuse = strict_value_lane
        effective_paper_min_legs: Optional[int]
        effective_paper_max_legs: Optional[int]
        if effective_paper_legs < 2:
            effective_paper_legs = None
            effective_paper_min_legs = None
            effective_paper_max_legs = None
            paper_accas = []
        else:
            if resolved_min_legs_setting is not None:
                effective_paper_min_legs = min(
                    int(resolved_min_legs_setting),
                    effective_paper_legs,
                )
                effective_paper_max_legs = effective_paper_legs
            else:
                effective_paper_min_legs = effective_paper_legs
                effective_paper_max_legs = effective_paper_legs
            # Variable 2-3 legs (Option 1) for strict value lanes; fixed size
            # falling down to available distinct games for legacy/standard lanes.
            paper_accas = build_accas(
                paper_candidates,
                legs=effective_paper_max_legs,
                min_legs=effective_paper_min_legs,
                max_legs=effective_paper_max_legs,
                limit=acca_limit,
                allow_provisional=not bool(paper_lane_options.get("require_calibrated_segment")),
                require_disjoint_legs=True,
                forbid_conflicting_game_sides=effective_forbid_opposing,
                forbid_alt_line_reuse=effective_forbid_alt_line_reuse,
                min_leg_odds=effective_min_leg_odds,
                min_leg_probability=effective_min_leg_probability,
                min_combined_odds=effective_min_combined_odds,
                max_combined_odds=effective_max_combined_odds,
                ranking_metric=effective_ranking_metric,
                max_claimed_edge=effective_max_claimed_edge,
                edge_flag_threshold=effective_edge_flag_threshold,
            )
        paper_ticket_policy = {
            "requested_legs": acca_legs,
            "min_legs": resolved_min_legs_setting,
            "max_legs": acca_legs if resolved_min_legs_setting is not None else None,
            "effective_paper_legs": effective_paper_legs,
            "limit": acca_limit,
            "ranking_metric": effective_ranking_metric,
            "min_leg_odds": effective_min_leg_odds,
            "min_leg_probability": effective_min_leg_probability,
            "min_combined_odds": effective_min_combined_odds,
            "max_combined_odds": effective_max_combined_odds,
            "forbid_conflicting_game_sides": effective_forbid_opposing,
            "forbid_alt_line_reuse": effective_forbid_alt_line_reuse,
            "max_claimed_edge": effective_max_claimed_edge,
            "edge_flag_threshold": effective_edge_flag_threshold,
        }
        for acca in paper_accas:
            acca["individual_pick_filter"] = dict(paper_pick_filter)
        market_counts = Counter(f"{forecast.period}:{forecast.market}" for forecast in current)
        eligible_games = {
            forecast.game_id for forecast in current if forecast.eligibility.get("acca_eligible")
        }
        provisional_rows = [
            forecast for forecast in current if is_provisional_sample_only(forecast)
        ]
        provisional_games = {forecast.game_id for forecast in provisional_rows}
        paper_candidate_games = eligible_games | provisional_games
        paper_quality_candidate_games = {forecast.game_id for forecast in paper_candidates}
        feature_use_manifest = build_feature_use_manifest(
            league=self.league,
            games=games,
            upcoming=upcoming,
            store=self.store,
            as_of_utc=as_of_utc,
            candidate_contexts=espn_player_context_candidates,
            result_delay_hours=self.forecast_config.result_available_after_hours,
        )
        empirical_lane_readiness = self._empirical_lane_readiness(
            finals=finals,
            upcoming=upcoming,
            current=current,
            replay_records=records,
            profiles=current_profiles,
        )
        serialized_forecasts = []
        for forecast in current:
            row = forecast.to_dict()
            if slate_window is not None:
                row["preview"] = forecast.game_id in preview_game_ids
            serialized_forecasts.append(row)
        slate_window_report: Optional[Dict[str, Any]] = None
        if slate_window is not None:
            preview_forecast_rows = sum(
                1 for forecast in current if forecast.game_id in preview_game_ids
            )
            slate_window_report = {
                **slate_window,
                "preview_games_forecasted": len(preview_game_ids),
                "preview_forecast_rows": preview_forecast_rows,
                "service_dropped_beyond_window": service_dropped_beyond_window,
                "service_dropped_past_target": service_dropped_past_target,
            }
        return {
            "schema_version": "magolide.market_forecasts",
            "status": "decision_support_only",
            "league": self.league.value,
            "generated_utc": as_of_utc,
            "target_date": date_yyyymmdd,
            **(
                {"slate_window": slate_window_report}
                if slate_window_report is not None
                else {}
            ),
            "model_version": MODEL_VERSION,
            "execution": {
                "external_betting_writes": False,
                "guaranteed_winners": False,
                "certification": "none",
            },
            "capabilities": {
                "league_operator_policy": (
                    "euroleague_strict_named_book_ticket_lane"
                    if self.league is League.EUROLEAGUE
                    else "nba_calibrated_value_ticket_lane"
                    if self.league is League.NBA
                    else "wnba_calibrated_value_ticket_lane"
                    if self.league is League.WNBA
                    else "ncaa_m_calibrated_value_ticket_lane"
                    if self.league is League.NCAA_M
                    else "ncaa_w_calibrated_value_ticket_lane"
                    if self.league is League.NCAA_W
                    else "fiba_elw_empirical_history_with_betexplorer_direct_fallback"
                    if self.league is League.EUROLEAGUE_W
                    else "nba_g_league_empirical_history_with_betexplorer_direct_fallback"
                    if self.league is League.NBA_G_LEAGUE
                    else "standard_policy"
                ),
                "full_game_moneyline": [
                    "favorite_or_underdog_provider_probability",
                    "independent_empirical_history_distribution",
                ],
                "quarter_totals": [period.value for period in QUARTERS],
                "quarter_spreads": [period.value for period in QUARTERS],
                "first_half_1x2": ["home", "draw", "away"],
                "full_game_total": "provider_baseline_plus_historical_residuals",
                "highest_quarter": (
                    "Q1-Q4 highest-or-tied forecast; acca requires an exact "
                    "priced highest-quarter book market and dead-heat rules"
                ),
            },
            "walk_forward": {
                "method": "prequential_by_scheduled_tip",
                "result_available_after_hours": self.forecast_config.result_available_after_hours,
                "calibration_epoch_utc": self.calibration_config.calibration_epoch_utc,
                "historical_finals": len(finals),
                "graded_forecasts": len(records),
                "raw_metrics": probability_metrics(prequential),
                "prequential_calibrated_metrics": probability_metrics(prequential, calibrated=True),
                "replay_diagnostics": replay_diagnostics,
                "shadow_challenger": shadow_summary,
                "segments": [current_profiles[key].to_dict() for key in sorted(current_profiles)],
                "guards": [
                    "future_finals_excluded_per_forecast",
                    "historical_predictions_and_books_must_be_frozen_pre_tip",
                    "one_book_per_game_market_in_training",
                    "unreconciled_finals_excluded",
                    "pushes_excluded_from_win_loss_calibration",
                ],
            },
            "forecast_count": len(current),
            "forecasts_by_market": dict(sorted(market_counts.items())),
            "uncovered_games": uncovered,
            **(
                {"empirical_lane_readiness": empirical_lane_readiness}
                if empirical_lane_readiness is not None
                else {}
            ),
            "feature_use_audit": {
                "team_history_empirical": [
                    "reconciled pre-tip historical team scores and period scores",
                    "team/league scoring baselines and historical score residuals",
                    "current posted market line",
                ],
                "provider_prediction": [
                    "all valid latest-per-provider pre-tip probabilities as separate forecasts",
                    "provider expected scores/margin/total as separate hybrid line forecasts",
                ],
                "espn_player_context": (
                    "confirmed-out availability drives the separate "
                    "context_availability surface (bounded multiplicative scale "
                    "on the empirical surface only); the full candidate record "
                    "is preserved below for audit"
                ),
                "context_availability_surface": (
                    "full-game moneyline and line forecasts scaled by "
                    "confirmed-out player scoring contribution; requires a "
                    "point-in-time injury snapshot and window evidence for both "
                    "teams; own calibration segment; never blended into base "
                    "or provider surfaces; zero adjustment emits no forecasts"
                ),
                "espn_bpi_auxiliary_metrics": (
                    "finite numeric non-core BPI values are retained for audit; "
                    "not applied to probabilities, calibration, or eligibility"
                ),
                "source_coverage": "see feature_use_manifest for observed counts and league-specific support",
            },
            "feature_use_manifest": feature_use_manifest,
            "espn_player_context_candidates": espn_player_context_candidates,
            "forecasts": serialized_forecasts,
            "accas": {
                "mode": "paper_only",
                "pricing_evidence_status": "priced_lane_policy_applies",
                "paper_policy": (
                    "admits a provisional segment only with at least one graded non-push "
                    "sample when insufficient samples are the sole blocker; exact price, "
                    "team-history, push-risk, and probability-floor gates remain enforced; "
                    "paper tickets additionally require a positive recency-weighted, "
                    "shrinkage-adjusted ROI band from past settled individual picks; "
                    "qualifying selections remain available as singles, and the operator "
                    "freezes a one-unit paper single only when exactly one selection qualifies; "
                    "combo size falls to available distinct qualifying games"
                    + (
                        "; EuroLeague additionally requires an exact pre-tip selected-side quote, "
                        "positive calibrated expected value, and at least ten prior settled picks "
                        "in the matching model/market/period/probability/odds band"
                        if self.league is League.EUROLEAGUE
                        else f"; {self.league.value} additionally requires calibrated segments once calibrated history "
                        "exists, walk-forward Brier < 0.25, exact pre-tip named-book quotes, "
                        "positive calibrated expected value with p >= 60% and decimal odds >= 1.30, "
                        "at least ten prior eligible settled picks in the matching (league, market, period) "
                        "ROI band, and no opposing game sides across accas"
                        if self.league in CALIBRATED_VALUE_PAPER_LEAGUES
                        else ""
                    )
                ),
                "results_policy": "strict",
                "paper_results_policy": (
                    "strict_plus_sample_only_provisional_and_positive_roi_bands"
                    + (
                        "_plus_EUROLEAGUE_exact_pretip_price_positive_EV_and_10_pick_band_gate"
                        if self.league is League.EUROLEAGUE
                        else f"_plus_{self.league.value}_calibrated_brier_skill_positive_EV_and_10_pick_market_period_band_gate"
                        if self.league in CALIBRATED_VALUE_PAPER_LEAGUES
                        else ""
                    )
                ),
                "paper_lane": (
                    {
                        "name": "EUROLEAGUE_STRICT_NAMED_BOOK_VALUE_TICKET_LANE",
                        "role": "strict ticket-only lane; aggregate consensus quotes are excluded",
                        "requires_exact_selected_side_pre_tip_price": True,
                        "requires_named_book_quote": bool(
                            paper_lane_options.get("require_named_book_quote")
                        ),
                        "named_book_requirement_enforced": bool(
                            paper_lane_options.get("require_named_book_quote")
                        ),
                        "excluded_no_named_book_quote_candidates": int(
                            paper_pick_filter.get("excluded_no_named_book_quote_count") or 0
                        ),
                        "requires_positive_calibrated_expected_value": True,
                        "max_claimed_edge": effective_max_claimed_edge,
                        "edge_flag_threshold": effective_edge_flag_threshold,
                        "excluded_implausible_edge_candidates": int(
                            paper_pick_filter.get("excluded_implausible_edge_count") or 0
                        ),
                        "minimum_prior_settled_picks_in_matching_roi_band": 10,
                        "roi_band_scope": [
                            "league", "market", "period", "model", "calibrated_probability_band",
                            "individual_odds_band",
                        ],
                        "history_is_past_only_with_result_delay": True,
                        "status": paper_pick_filter["status"],
                        "candidate_pool_picks": paper_pick_filter["candidate_pool_pick_count"],
                        "point_in_time_priced_candidates": paper_pick_filter[
                            "candidate_with_point_in_time_price_count"
                        ],
                        "positive_expected_value_candidates": paper_pick_filter[
                            "candidate_positive_expected_value_count"
                        ],
                        "qualifying_picks": paper_pick_filter["qualifying_pick_count"],
                    }
                    if self.league is League.EUROLEAGUE
                    else {
                        "name": f"{self.league.value}_CALIBRATED_VALUE_TICKET_LANE",
                        "role": "calibrated skill-gated named-book value lane",
                        "requires_exact_selected_side_pre_tip_price": True,
                        "requires_named_book_quote": True,
                        "requires_calibrated_segment": bool(
                            paper_lane_options.get("require_calibrated_segment")
                        ),
                        "maximum_segment_brier_score": 0.25,
                        "requires_model_beats_book_brier": True,
                        "requires_book_brier_non_inferior": True,
                        "min_book_brier_samples": 30,
                        "min_book_brier_edge": 0.002,
                        "requires_book_brier_se_margin": True,
                        "book_brier_se_cap": BOOK_BRIER_NON_INFERIOR_SE_CAP,
                        "excludes_away_back_to_back": True,
                        "excluded_uncalibrated_segment_candidates": int(
                            paper_pick_filter.get("excluded_uncalibrated_segment_count") or 0
                        ),
                        "excluded_segment_brier_candidates": int(
                            paper_pick_filter.get("excluded_segment_brier_count") or 0
                        ),
                        "excluded_worse_than_book_brier_candidates": int(
                            paper_pick_filter.get("excluded_worse_than_book_brier_count") or 0
                        ),
                        "excluded_away_back_to_back_candidates": int(
                            paper_pick_filter.get("excluded_away_back_to_back_count") or 0
                        ),
                        "requires_positive_calibrated_expected_value": True,
                        "min_leg_probability": PAPER_MIN_LEG_PROBABILITY,
                        "min_leg_odds": PAPER_MIN_LEG_ODDS,
                        "max_claimed_edge": effective_max_claimed_edge,
                        "edge_flag_threshold": effective_edge_flag_threshold,
                        "excluded_implausible_edge_candidates": int(
                            paper_pick_filter.get("excluded_implausible_edge_count") or 0
                        ),
                        "minimum_prior_settled_picks_in_matching_roi_band": 10,
                        "minimum_adjusted_roi_for_band": 0.02,
                        "roi_history_eligible_only": True,
                        "forbids_conflicting_game_sides_across_accas": True,
                        "forbids_alt_line_reuse_across_accas": True,
                        "roi_band_scope": [
                            "league", "market", "period",
                        ],
                        "history_is_past_only_with_result_delay": True,
                        "status": paper_pick_filter["status"],
                        "candidate_pool_picks": paper_pick_filter.get(
                            "candidate_pool_pick_count",
                            paper_pick_filter["candidate_pick_count"],
                        ),
                        "point_in_time_priced_candidates": paper_pick_filter.get(
                            "candidate_with_point_in_time_price_count",
                            paper_pick_filter["candidate_pick_count"],
                        ),
                        "positive_expected_value_candidates": paper_pick_filter.get(
                            "candidate_positive_expected_value_count",
                            paper_pick_filter["candidate_pick_count"],
                        ),
                        "qualifying_picks": paper_pick_filter["qualifying_pick_count"],
                    }
                    if self.league in CALIBRATED_VALUE_PAPER_LEAGUES
                    else None
                ),
                "paper_ticket_policy": paper_ticket_policy,
                "paper_pick_filter": paper_pick_filter,
                "paper_single_picks": paper_single_picks,
                "paper_single_pick_count": len(paper_single_picks),
                "paper_ticket_leg_reuse_policy": (
                    "no_reused_wager_selections_or_opposing_game_sides"
                    if self.league in CALIBRATED_VALUE_PAPER_LEAGUES
                    else "no_reused_wager_selections"
                ),
                "paper_single_ticket_policy": (
                    "freeze_one_unit_paper_single_only_when_exactly_one_"
                    "roi_qualified_selection_exists"
                ),
                "paper_ticket_leg_count_policy": (
                    "use_minimum_of_requested_legs_and_distinct_roi_qualified_games; "
                    "combination_requires_at_least_two_games"
                ),
                "requested_legs": acca_legs,
                "effective_paper_legs": effective_paper_legs,
                "roi_qualified_single_games": qualified_game_count,
                "requested_limit": acca_limit,
                "eligible_games": len(eligible_games),
                "strict_eligible_games": len(eligible_games),
                "provisional_sample_only_rows": len(provisional_rows),
                "provisional_sample_only_games": len(provisional_games),
                "paper_candidate_games": len(paper_candidate_games),
                "paper_quality_candidate_picks": paper_pick_filter["qualifying_pick_count"],
                "paper_excluded_no_named_book_quote_rows": int(
                    paper_pick_filter.get("excluded_no_named_book_quote_count") or 0
                ),
                # A calibration twin is the same bet priced by a second model.
                # Only the better-evidenced row is wager-eligible (see
                # harness.resolve_calibration_twins); the rest stay on the card
                # as audit-only. Both counts make that demotion visible instead
                # of leaving it to be inferred from a missing eligible row.
                "calibration_twin_superseded_rows": sum(
                    1
                    for forecast in current
                    if "superseded_by_calibration_twin"
                    in ((forecast.eligibility or {}).get("reasons") or [])
                ),
                "calibration_twin_disagreement_rows": sum(
                    1
                    for forecast in current
                    if "calibration_twin_disagreement"
                    in ((forecast.eligibility or {}).get("advisories") or [])
                ),
                "paper_quality_candidate_games": len(paper_quality_candidate_games),
                "ranking": "probability_price_blend_after_pick_filter",
                "paper_acca_eligible_games": acca_pool_games,
                "paper_acca_eligible_rows": len(acca_pool),
                "paper_acca_blockers": [
                    reason for reason, _ in acca_blockers.most_common(4)
                ],
                "paper_result_count": len(paper_accas),
                "strict_result_count": len(strict_accas),
                "results": strict_accas,
                "strict_results": strict_accas,
                "paper_results": paper_accas,
            },
        }


def write_market_report(path: str, report: Dict[str, Any]) -> str:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    raw = (json.dumps(report, indent=2, sort_keys=True, default=str) + "\n").encode()
    if target.exists() and target.read_bytes() == raw:
        return str(target)
    temporary = target.with_suffix(".json.tmp")
    temporary.write_bytes(raw)
    os.replace(temporary, target)
    return str(target)


__all__ = ["MarketForecastService", "write_market_report"]
