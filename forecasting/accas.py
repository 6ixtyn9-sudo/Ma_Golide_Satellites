"""Highest-estimated-probability acca construction from calibrated legs."""

from __future__ import annotations

import bisect
import hashlib
import heapq
import math
from datetime import timedelta
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from ingestion.identity import parse_utc

from .bet_config import DEFAULTS as BET_CONFIG_DEFAULTS
from .types import Forecast

#: The cheapest price a paper ticket leg may carry, from the data-driven config
#: (``minTicketLegOdds``). A leg below it cannot pay for its own risk: on
#: 2026-11-24 the NCAA_M lane printed five "3-leg accas" whose best price was
#: @1.003 -- a full unit risked for 0.3% -- because ESPN reports -100000 as the
#: moneyline for a lopsided game and the builder ranks legs by probability alone.
#: The lane still had 376 priced, eligible picks at 1.20 or better, so the floor
#: removes the absurd tickets and nothing else.
MIN_TICKET_LEG_DECIMAL = float(BET_CONFIG_DEFAULTS["minTicketLegOdds"])

#: The most expensive price a paper ticket leg may carry (``maxTicketLegOdds``).
#: A ceiling keeps the price-aware ranking inside the range the local model can
#: actually speak about: on 2026-11-24 it rated Rice at p=72% against a 3.50
#: quote (+152% claimed edge), and a ranking free to reach that leg assembled a
#: 10.4 acca claiming +194% expected value -- a model overclaim dressed up as an
#: opportunity. With the ceiling the same slate's best ticket was @2.09.
MAX_TICKET_LEG_DECIMAL = float(BET_CONFIG_DEFAULTS["maxTicketLegOdds"])

#: How much of a ticket's ranking is price rather than probability, from the
#: data-driven config (``ticketRankingPriceWeight``). Ranking by probability
#: alone is not neutral: it always walks to the shortest prices on the board,
#: which is how five NCAA_M "3-leg accas" arrived at @1.003 on 2026-11-24 even
#: though the floor now blocks the individual 1.001 legs. A blend keeps
#: probability primary and lets a 1.90 leg outrank a 1.22 leg when the
#: probabilities are close, which is what a bill of bets actually wants.
TICKET_RANKING_PRICE_WEIGHT = float(BET_CONFIG_DEFAULTS["ticketRankingPriceWeight"])

#: Unified paper-ticket construction defaults:
#: - Variable 2–3 legs, limit 3, upper combined-odds ceiling 5.00 with no
#:   forced minimum combined-odds floor (removing the 3.30 floor stops the
#:   builder from stretching into overclaimed longshots just to clear a floor).
#: - Exact Kelly log-growth ranking g*(p, O) with stake-normalization term.
#: - Audit flag at EV > 10% and hard micro-shock cap at EV > 15%.
PAPER_MIN_ACCA_LEGS = 2
PAPER_MAX_ACCA_LEGS = 3
#: CBA builds bigger paper accas than the standard cap, and only CBA does.
#: A k-leg acca multiplies the per-leg edge: (1 + r)^k - 1. The lane's own 42
#: settled priced legs, grouped in arrival order, returned +12.1 % per leg
#: alone but +72.4 % at three legs and +228.6 % at five -- eight five-leg
#: tickets, three of them won, so that last number is a direction, not a
#: measurement. What makes the direction safe to act on is that the same 42
#: legs split on the model's own price: legs it priced above the book (n=19,
#: mean 2.233) returned +26.9 % per leg, legs it priced below the book (n=23,
#: mean 1.204) returned -0.2 % -- break-even. Compounding a break-even leg is
#: harmless; compounding a positive one is the whole point. The cap only binds
#: when a slate offers more priced qualifying legs than three, which CBA did on
#: 2 of 18 days, so the lane still sizes to what it can price: min(5, games).
CBA_MAX_ACCA_LEGS = 5
PAPER_ACCA_LIMIT = 3
PAPER_MIN_COMBINED_ODDS: Optional[float] = None
PAPER_MAX_COMBINED_ODDS = 5.00
PAPER_MIN_LEG_ODDS = 1.30
PAPER_MIN_LEG_PROBABILITY = 0.60
#: Pre-registered p-floor experiment (issue #331). NCAA_W totals legs below
#: the global 0.60 floor returned +24.9% on n=113 graded legs in the
#: Dec/Jan lane-timing census (CI +8.1..+41.7pp) -- nominally significant,
#: not conclusive after multiplicity across the cells examined. This is a
#: paper-only relaxation to the lowest calibration band floor (0.50) for
#: that one cell; every other gate (positive-ROI band, segment Brier, EV > 0,
#: odds >= 1.30, claimed-edge cap) still applies unchanged.
#: Kill criteria: revert if the cell's graded n reaches 200 with an ROI
#: confidence interval including <= 0, or its CLV lower bound falls below
#: +1.0pp. Overrides may only lower the floor for their cell, never below
#: the 0.50 band floor, and are echoed into the frozen paper_pick_filter.
PAPER_MIN_LEG_PROBABILITY_OVERRIDES: Dict[Tuple[str, str], float] = {
    ("NCAA_W", "total"): 0.50,
}
BOOK_BRIER_NON_INFERIOR_SE_CAP = 0.01
EDGE_FLAG_THRESHOLD = 0.10
MAX_CLAIMED_EDGE = 0.15
RANKING_METRIC_BLEND = "probability_price_blend"
RANKING_METRIC_KELLY = "kelly_log_growth"
VALID_RANKING_METRICS = frozenset({RANKING_METRIC_BLEND, RANKING_METRIC_KELLY})


def kelly_log_growth(probability: float, decimal_odds: float) -> float:
    """Exact full-Kelly expected log-wealth growth rate ``g*(p, O)``.

    For win probability ``p`` and decimal odds ``O`` (net odds ``O - 1``), the
    optimal Kelly stake fraction is ``f* = (p * O - 1) / (O - 1)`` and the
    resulting expected log growth per unit bankroll is:

        g*(p, O) = p * ln(p * O) + (1 - p) * ln(O * (1 - p) / (O - 1))

    At identical positive EV, shorter prices score higher than longshots
    because of lower variance drag (the ``O / (O - 1)`` stake-normalization
    term). Returns ``-inf`` whenever ``p * O <= 1.0`` or inputs are invalid.
    """
    if (
        isinstance(probability, bool)
        or isinstance(decimal_odds, bool)
        or not math.isfinite(probability)
        or not math.isfinite(decimal_odds)
        or decimal_odds <= 1.0
        or probability <= 0.0
        or probability > 1.0
    ):
        return float("-inf")
    if probability * decimal_odds <= 1.0:
        return float("-inf")
    if probability >= 1.0:
        return math.log(decimal_odds)
    return probability * math.log(probability * decimal_odds) + (
        1.0 - probability
    ) * math.log(decimal_odds * (1.0 - probability) / (decimal_odds - 1.0))


def _ticket_ranking_score(
    row: Forecast, *, price_weight: Optional[float] = None
) -> float:
    """A ticket leg's ranking score: ``log p`` blended with ``log price``.

    ``price_weight=0.0`` reproduces the old pure-probability ranking;
    ``price_weight=0.5`` is the log of ``p * price`` (expected value per unit);
    ``price_weight=1.0`` chases price alone. The default sits at 0.15 (from
    ``ticketRankingPriceWeight``) because the model's edge over the market is
    small, so a full EV ranking would mostly rank noise, while ignoring price
    entirely produced tickets that could not pay for their own risk.

    The score is additive across legs, which is what keeps the k-best
    enumeration in :func:`build_accas` valid.
    """

    weight = TICKET_RANKING_PRICE_WEIGHT if price_weight is None else price_weight
    probability = float(row.calibrated_probability or 0.0)
    price = float(row.decimal_price or 0.0)
    if not (0.0 < probability <= 1.0) or price <= 1.0:
        return float("-inf")
    return (1.0 - weight) * math.log(probability) + weight * math.log(price)


def _ticket_rank(row: Forecast, *, price_weight: Optional[float] = None) -> tuple:
    """Sort key: blended ticket score first, then the stable identity ties."""

    return (
        -_ticket_ranking_score(row, price_weight=price_weight),
        row.game_id,
        *_candidate_rank(row)[1:],
    )


def is_provisional_sample_only(forecast: Forecast) -> bool:
    """Whether sample size is the forecast's sole remaining acca blocker.

    This is a narrow paper-exploration exception, not a general eligibility
    override. At least one graded non-push observation must exist, and the
    ordinary eligibility reasons must contain no other blocker.
    """
    eligibility = forecast.eligibility or {}
    if eligibility.get("acca_eligible") is not False:
        return False
    reasons = eligibility.get("reasons")
    if not isinstance(reasons, (list, tuple, set)):
        return False
    if set(reasons) != {"insufficient_walk_forward_samples"}:
        return False
    calibration = forecast.calibration
    if not isinstance(calibration, dict):
        return False
    if (
        calibration.get("status") != "provisional"
        or calibration.get("sufficient_for_accas") is not False
    ):
        return False
    n = calibration.get("n")
    if isinstance(n, bool) or not isinstance(n, int) or n < 1:
        return False
    minimum = calibration.get("minimum_samples")
    if minimum is not None and (
        isinstance(minimum, bool)
        or not isinstance(minimum, int)
        or minimum < 1
        or n >= minimum
    ):
        return False
    return True


def _candidate_rank(row: Forecast) -> tuple:
    return (
        -(row.calibrated_probability or 0.0),
        row.market,
        row.period,
        row.source,
        row.selection,
        row.book.key if row.book else "",
        row.forecast_id,
    )


def _history_canonical_rank(
    row: Forecast,
    empirical_segment_brier: Dict[Tuple[str, str, str, str], float] | None = None,
) -> tuple:
    """Canonical ordering when deduplicating historical settled wagers.

    Matches :func:`forecasting.harness._calibration_evidence_rank`: a
    walk-forward sufficient segment with lower ``brier_score`` owns the
    historical wager instead of letting an overconfident weak model erase
    the sharper model's settled ROI history. When older compacted audit rows
    omit ``calibration.brier_score``, falls back to the segment's past-only
    empirical Brier score computed from the same settled history pool.
    """

    calibration = row.calibration or {}
    sufficient = calibration.get("sufficient_for_accas") is True
    brier = calibration.get("brier_score")
    has_brier = (
        isinstance(brier, (int, float))
        and not isinstance(brier, bool)
        and math.isfinite(float(brier))
    )
    if not has_brier and empirical_segment_brier is not None:
        fallback = empirical_segment_brier.get(
            (row.league, row.market, row.period, row.source)
        )
        if fallback is not None and math.isfinite(fallback):
            brier = fallback
            has_brier = True
    use_brier = sufficient and has_brier
    is_main_line = bool(getattr(row.book, "main_line", True)) if row.book is not None else False
    return (
        0 if sufficient else 1,
        0 if use_brier else 1,
        float(brier) if use_brier else float("inf"),
        0 if has_brier else 1,
        float(brier) if has_brier else float("inf"),
        0 if is_main_line else 1,
        _candidate_rank(row),
    )


def _is_named_book_priced(forecast: Forecast) -> bool:
    """Whether a row's quote is a bookmaker's own, not an aggregate average.

    A lane that declares ``requires_named_book_quote`` may not be priced by a
    consensus average, however exact the number is. ``price_provenance`` is the
    only field that says which this is -- ``price_provenance_label`` exists so
    the answer is also legible on a card.
    """

    book = forecast.book
    if book is None:
        return False
    provenance = getattr(book, "price_provenance", None)
    return str(getattr(provenance, "value", provenance)) == "named_book"


def _eligible_candidate_picks(
    forecasts: Iterable[Forecast],
    *,
    allow_provisional: bool = False,
    min_leg_odds: Optional[float] = None,
    max_leg_odds: Optional[float] = None,
    min_leg_probability: Optional[float] = None,
) -> List[Forecast]:
    """Return one usable model row per exact wager selection.

    A row priced outside ``[MIN_TICKET_LEG_DECIMAL, MAX_TICKET_LEG_DECIMAL]`` is
    not usable for a paper ticket and is dropped here, before bands, singles or
    acca legs are built, so every downstream count agrees on what is on the
    table.
    """
    min_odds = MIN_TICKET_LEG_DECIMAL if min_leg_odds is None else float(min_leg_odds)
    max_odds = MAX_TICKET_LEG_DECIMAL if max_leg_odds is None else float(max_leg_odds)
    min_prob = None if min_leg_probability is None else float(min_leg_probability)
    by_wager: Dict[Tuple[str, str, str, str, str, str], Forecast] = {}
    for forecast in forecasts:
        if not (forecast.eligibility or {}).get("acca_eligible"):
            if not allow_provisional or not is_provisional_sample_only(forecast):
                continue
        probability = forecast.calibrated_probability
        price = forecast.decimal_price
        if (
            probability is None
            or isinstance(probability, bool)
            or not math.isfinite(probability)
            or not 0.0 < probability <= 1.0
            or (min_prob is not None and probability < min_prob)
            or price is None
            or not math.isfinite(price)
            or not min_odds <= price <= max_odds
        ):
            continue
        wager_key = _wager_leg_key(
            forecast.league,
            forecast.game_id,
            forecast.market,
            forecast.period,
            forecast.selection,
            forecast.line,
        )
        previous = by_wager.get(wager_key)
        if previous is None or _candidate_rank(forecast) < _candidate_rank(previous):
            by_wager[wager_key] = forecast
    return sorted(by_wager.values(), key=_candidate_rank)


def _best_leg_per_game(
    forecasts: Iterable[Forecast],
    *,
    allow_provisional: bool = False,
    min_leg_odds: Optional[float] = None,
    max_leg_odds: Optional[float] = None,
    min_leg_probability: Optional[float] = None,
) -> List[Forecast]:
    grouped: Dict[Tuple[str, str], List[Forecast]] = {}
    for forecast in _eligible_candidate_picks(
        forecasts,
        allow_provisional=allow_provisional,
        min_leg_odds=min_leg_odds,
        max_leg_odds=max_leg_odds,
        min_leg_probability=min_leg_probability,
    ):
        grouped.setdefault((forecast.league, forecast.game_id), []).append(forecast)
    best = [rows[0] for rows in grouped.values()]
    # One best row per fixture: calibrated probability first, then stable
    # identities. Price enters the *ticket* ranking later
    # (``_ticket_ranking_score``), not the choice of which row represents a
    # fixture -- otherwise a long-priced row could stand in for a short-priced
    # one of the same game.
    best.sort(
        key=lambda row: (
            -(row.calibrated_probability or 0.0),
            row.league,
            row.game_id,
            row.market,
            row.period,
            row.source,
            row.forecast_id,
        )
    )
    return best


def ticket_leg_pool(
    forecasts: Iterable[Forecast],
    *,
    allow_provisional: bool = False,
    min_leg_odds: Optional[float] = None,
    min_leg_probability: Optional[float] = None,
) -> List[Forecast]:
    """Legs a multi-leg ticket could actually be built from, one per fixture.

    Public wrapper over the builder's own pool so a caller can report *why* a
    ticket was not built instead of guessing. On 2026-11-24 the NCAA_W card said
    "9 of 14 candidate picks passed individual-pick ROI; no multi-leg acca was
    produced" -- true, and useless: nine picks qualified for a single, none was
    ``acca_eligible``, and only this pool can answer that.
    """

    return _best_leg_per_game(
        forecasts,
        allow_provisional=allow_provisional,
        min_leg_odds=min_leg_odds,
        min_leg_probability=min_leg_probability,
    )


def _probability_band(probability: float) -> str:
    if probability < 0.50:
        return "<0.50"
    if probability < 0.60:
        return "0.50-<0.60"
    if probability < 0.70:
        return "0.60-<0.70"
    if probability < 0.80:
        return "0.70-<0.80"
    if probability < 0.90:
        return "0.80-<0.90"
    return "0.90-1.00"


def _odds_band(price: float) -> str:
    if price < 1.20:
        return "1.00-<1.20"
    if price < 1.50:
        return "1.20-<1.50"
    if price < 2.00:
        return "1.50-<2.00"
    return "2.00+"


def _roi_stats() -> dict:
    return {
        "count": 0,
        "wins": 0,
        "losses": 0,
        "pushes": 0,
        "raw_profit": 0.0,
        "raw_stake": 0.0,
        "weighted_profit": 0.0,
        "weighted_stake": 0.0,
    }


def _record_roi(stats: dict, outcome: str, price: float, recency_weight: float) -> None:
    profit = price - 1.0 if outcome == "win" else -1.0 if outcome == "loss" else 0.0
    stats["count"] += 1
    stats[{"win": "wins", "loss": "losses", "push": "pushes"}[outcome]] += 1
    stats["raw_profit"] += profit
    stats["raw_stake"] += 1.0
    stats["weighted_profit"] += profit * recency_weight
    stats["weighted_stake"] += recency_weight


def _roi(stats: dict) -> float | None:
    stake = stats["weighted_stake"]
    return stats["weighted_profit"] / stake if stake > 0 else None


def _observed_roi(stats: dict) -> float | None:
    stake = stats["raw_stake"]
    return stats["raw_profit"] / stake if stake > 0 else None


def _shrink_roi(stats: dict, prior_roi: float | None, prior_strength: float) -> float | None:
    if prior_roi is None:
        return _roi(stats)
    stake = stats["weighted_stake"]
    return (stats["weighted_profit"] + prior_strength * prior_roi) / (
        stake + prior_strength
    )


def _same_historical_scope(forecast: Forecast) -> bool:
    """Reject malformed or post-tip book evidence without requiring legacy scope fields."""
    book = forecast.book
    if book is None or not book.pre_match:
        return False
    try:
        scheduled = parse_utc(forecast.scheduled_utc)
        observed = parse_utc(book.observed_utc)
    except (TypeError, ValueError):
        return False
    if observed >= scheduled:
        return False
    if forecast.market in {"spread", "total"} and forecast.line is None:
        return False
    for observed_scope, expected_scope in (
        (book.game_id, forecast.game_id),
        (book.market, forecast.market),
        (book.period, forecast.period),
    ):
        if observed_scope not in (None, "") and observed_scope != expected_scope:
            return False
    if book.line is not None:
        if forecast.line is None:
            return False
        try:
            if not math.isclose(
                float(book.line), float(forecast.line), rel_tol=0.0, abs_tol=1e-9
            ):
                return False
        except (OverflowError, TypeError, ValueError):
            return False
    return True


def _implied_book_probability(forecast: Forecast) -> Optional[float]:
    """Return devigged book probability when full side prices exist, else 1/price."""
    try:
        price = forecast.decimal_price
    except (OverflowError, TypeError, ValueError):
        return None
    if (
        price is None
        or isinstance(price, bool)
        or not isinstance(price, (int, float))
        or not math.isfinite(float(price))
        or float(price) <= 1.0
    ):
        return None
    selected_inv = 1.0 / float(price)
    book = forecast.book
    side_prices = (
        book.prices if book is not None and isinstance(getattr(book, "prices", None), dict) else None
    )
    if side_prices:
        # Only devig when the selected quote belongs to this book's side_prices
        # vintage; never devig a stale quote against a different book margin.
        matched = side_prices.get(forecast.selection)
        if (
            matched is not None
            and not isinstance(matched, bool)
            and isinstance(matched, (int, float))
            and math.isfinite(float(matched))
            and float(matched) > 1.0
            and abs(float(matched) - float(price)) <= 1e-6
        ):
            valid_invs = []
            for raw_price in side_prices.values():
                if (
                    raw_price is None
                    or isinstance(raw_price, bool)
                    or not isinstance(raw_price, (int, float))
                    or not math.isfinite(float(raw_price))
                    or float(raw_price) <= 1.0
                ):
                    continue
                valid_invs.append(1.0 / float(raw_price))
            if len(valid_invs) >= 2:
                total_inv = sum(valid_invs)
                if total_inv > 0.0:
                    devigged = selected_inv / total_inv
                    if 0.0 < devigged < 1.0:
                        return devigged
    return selected_inv


def summarize_paired_book_brier(
    entries: Sequence[Tuple[float, float]],
    *,
    min_edge: float = 0.0,
    require_se_margin: bool = False,
    se_cap: Optional[float] = None,
) -> Dict[str, Any]:
    """Compute paired Model-vs-Book Brier summary with strict & non-inferior verdicts."""
    n = len(entries)
    if n <= 0:
        return {
            "n": 0,
            "model_brier": None,
            "book_brier": None,
            "brier_delta": None,
            "brier_delta_se": None,
            "required_brier_edge": None,
            "beats_book": None,
            "non_inferior_tolerance": None,
            "non_inferior_to_book": None,
        }
    mod_b = sum(mod_sq for mod_sq, _ in entries) / n
    book_b = sum(book_sq for _, book_sq in entries) / n
    delta = mod_b - book_b
    if n >= 2:
        diffs = [mod_sq - book_sq for mod_sq, book_sq in entries]
        var = sum((diff - delta) ** 2 for diff in diffs) / (n - 1)
        paired_se = math.sqrt(max(0.0, var) / n)
    else:
        paired_se = 0.0
    required_edge = float(min_edge)
    if require_se_margin:
        required_edge = max(required_edge, paired_se)
    if required_edge > 0.0:
        beats_book = (book_b - mod_b) >= required_edge
    else:
        beats_book = mod_b < book_b
    capped_se = min(paired_se, float(se_cap)) if se_cap is not None else paired_se
    non_inferior_tol = max(float(min_edge), capped_se) if require_se_margin else float(min_edge)
    non_inferior_to_book = delta <= non_inferior_tol
    return {
        "n": n,
        "model_brier": round(mod_b, 6),
        "book_brier": round(book_b, 6),
        "brier_delta": round(delta, 6),
        "brier_delta_se": round(paired_se, 6),
        "required_brier_edge": round(required_edge, 6),
        "beats_book": beats_book,
        "non_inferior_tolerance": round(non_inferior_tol, 6),
        "non_inferior_to_book": non_inferior_to_book,
    }


def _is_away_back_to_back_selection(forecast: Forecast) -> bool:
    """True when selecting the road away side on a back-to-back (non-neutral)."""
    if forecast.selection != "away" or forecast.market not in {"moneyline", "spread"}:
        return False
    evidence = forecast.venue_rest_evidence
    return (
        isinstance(evidence, dict)
        and evidence.get("away_back_to_back") is True
        and evidence.get("neutral_site") is not True
    )


def filter_paper_candidate_picks(
    forecasts: Iterable[Forecast],
    historical_forecasts: Iterable[Forecast] = (),
    *,
    as_of_utc: str,
    history_source: str = "prequential_settled_individual_forecasts",
    paired_history: Iterable[Forecast] = (),
    half_life_days: float = 14.0,
    prior_strength: float = 3.0,
    result_available_after_hours: float = 4.0,
    minimum_historical_picks_for_band: int = 1,
    minimum_adjusted_roi: float = 0.0,
    require_positive_expected_value: bool = False,
    require_point_in_time_price: bool = False,
    require_named_book_quote: bool = False,
    require_calibrated_segment: bool = False,
    maximum_segment_brier_score: float | None = None,
    require_model_beats_book_brier: bool = False,
    min_book_brier_samples: int = 30,
    min_book_brier_edge: float = 0.0,
    require_book_brier_se_margin: bool = False,
    allow_book_brier_non_inferior: bool = False,
    book_brier_se_cap: float | None = None,
    roi_band_granularity: str = "probability_odds_band",
    roi_history_eligible_only: bool = False,
    min_candidate_odds: float | None = None,
    min_candidate_probability: float | None = None,
    min_candidate_probability_overrides: Dict[Tuple[str, str], float] | None = None,
    exclude_away_back_to_back: bool = False,
    max_claimed_edge: float | None = None,
    edge_flag_threshold: float | None = None,
    admit_cold_start_bands: bool = True,
) -> tuple[List[Forecast], dict]:
    """Route paper picks through adaptive, market-specific positive-ROI bands.

    Band performance uses prior settled *individual picks* at their preserved
    pre-tip prices; acca results are never inputs. Exact duplicate wagers count
    once. ROI is flat-stake profit (win: price minus one, loss: minus one,
    push: zero), weighted by recency, then shrunk toward model, market, and
    league baselines. A candidate band must itself have at least one settled
    pick, positive recency-weighted ROI, and positive adjusted ROI. There is no
    long sample-size qualification period and an unseen band cannot inherit
    eligibility merely from a positive parent baseline.

    Named-book lanes (strict contract)
    ----------------------------------
    ``require_named_book_quote`` makes a lane's *declared* contract operative.
    ``EUROLEAGUE_STRICT_NAMED_BOOK_VALUE_TICKET_LANE`` has always said
    "aggregate consensus quotes are excluded" and set
    ``requires_named_book_quote: true``, but nothing read it: the global policy
    accepts a consensus average so aggregate-only lanes can price paper tickets,
    and the strict lane inherited that as if it were its own. On 2026-11-25 that
    lane priced 5 of 11 eligible rows and all 4 strict acca candidates on quotes
    its own data labels "AGGREGATE CONSENSUS AVERAGE — NOT A NAMED-BOOK QUOTE".
    A lane that declares the stricter contract now gets it, and the excluded
    count is reported instead of the rows vanishing.

    Cold start (operator decision 2026-11-22)
    -----------------------------------------
    A band is admitted *once* while the lane has settled nothing at all: if
    ``historical_count`` is zero there is no ROI to require, and refusing every
    band would deadlock a new lane permanently -- it can never settle the picks
    that would qualify it. That admission is narrow and self-terminating: it
    applies only when the whole scope has zero settled individual picks, only to
    bands with zero history, and it stops the moment one pick settles. Each
    admitted band is stamped ``qualification_basis=cold_start_no_settled_history``
    in ``bands`` and counted in ``cold_start`` so a reader can see it was an
    admission, not a measured ROI.
    """
    for name, value, allow_zero in (
        ("ROI-band half-life", half_life_days, False),
        ("ROI-band prior strength", prior_strength, False),
        ("result-availability delay", result_available_after_hours, True),
    ):
        if (
            isinstance(value, bool)
            or not isinstance(value, (int, float))
            or not math.isfinite(value)
            or value < 0
            or (not allow_zero and value == 0)
        ):
            qualifier = "non-negative" if allow_zero else "positive"
            raise ValueError(f"{name} must be finite and {qualifier}")
    if (
        isinstance(minimum_historical_picks_for_band, bool)
        or not isinstance(minimum_historical_picks_for_band, int)
        or minimum_historical_picks_for_band < 1
    ):
        raise ValueError("minimum historical picks for band must be a positive integer")
    if (
        isinstance(minimum_adjusted_roi, bool)
        or not isinstance(minimum_adjusted_roi, (int, float))
        or not math.isfinite(float(minimum_adjusted_roi))
        or float(minimum_adjusted_roi) < 0.0
    ):
        raise ValueError("minimum_adjusted_roi must be finite and non-negative")
    if not isinstance(require_positive_expected_value, bool):
        raise ValueError("require_positive_expected_value must be a boolean")
    if not isinstance(require_point_in_time_price, bool):
        raise ValueError("require_point_in_time_price must be a boolean")
    if not isinstance(require_named_book_quote, bool):
        raise ValueError("require_named_book_quote must be a boolean")
    if not isinstance(require_calibrated_segment, bool):
        raise ValueError("require_calibrated_segment must be a boolean")
    if not isinstance(require_model_beats_book_brier, bool):
        raise ValueError("require_model_beats_book_brier must be a boolean")
    if (
        isinstance(min_book_brier_samples, bool)
        or not isinstance(min_book_brier_samples, int)
        or min_book_brier_samples < 1
    ):
        raise ValueError("min_book_brier_samples must be a positive integer")
    if (
        isinstance(min_book_brier_edge, bool)
        or not isinstance(min_book_brier_edge, (int, float))
        or not math.isfinite(float(min_book_brier_edge))
        or float(min_book_brier_edge) < 0.0
    ):
        raise ValueError("min_book_brier_edge must be finite and non-negative")
    if not isinstance(require_book_brier_se_margin, bool):
        raise ValueError("require_book_brier_se_margin must be a boolean")
    if not isinstance(allow_book_brier_non_inferior, bool):
        raise ValueError("allow_book_brier_non_inferior must be a boolean")
    if book_brier_se_cap is not None and (
        isinstance(book_brier_se_cap, bool)
        or not isinstance(book_brier_se_cap, (int, float))
        or not math.isfinite(float(book_brier_se_cap))
        or float(book_brier_se_cap) < 0.0
    ):
        raise ValueError("book_brier_se_cap must be finite and non-negative")
    if roi_band_granularity not in {"probability_odds_band", "market_period"}:
        raise ValueError(
            "roi_band_granularity must be 'probability_odds_band' or 'market_period'"
        )
    if not isinstance(roi_history_eligible_only, bool):
        raise ValueError("roi_history_eligible_only must be a boolean")
    if min_candidate_odds is not None and (
        isinstance(min_candidate_odds, bool)
        or not isinstance(min_candidate_odds, (int, float))
        or not math.isfinite(float(min_candidate_odds))
        or float(min_candidate_odds) <= 1.0
    ):
        raise ValueError("min_candidate_odds must be finite and > 1.0")
    if min_candidate_probability is not None and (
        isinstance(min_candidate_probability, bool)
        or not isinstance(min_candidate_probability, (int, float))
        or not math.isfinite(float(min_candidate_probability))
        or not 0.0 < float(min_candidate_probability) <= 1.0
    ):
        raise ValueError("min_candidate_probability must be in (0, 1]")
    normalized_overrides: Dict[Tuple[str, str], float] = {}
    if min_candidate_probability_overrides:
        for (ov_league, ov_market), ov_floor in min_candidate_probability_overrides.items():
            if (
                isinstance(ov_floor, bool)
                or not isinstance(ov_floor, (int, float))
                or not math.isfinite(float(ov_floor))
                or not 0.50 <= float(ov_floor) <= 1.0
            ):
                raise ValueError(
                    "min_candidate_probability_overrides floors must be in [0.50, 1]"
                )
            normalized_overrides[
                (str(ov_league).strip().upper(), str(ov_market).strip().lower())
            ] = float(ov_floor)
    if not isinstance(exclude_away_back_to_back, bool):
        raise ValueError("exclude_away_back_to_back must be a boolean")
    if maximum_segment_brier_score is not None and (
        isinstance(maximum_segment_brier_score, bool)
        or not isinstance(maximum_segment_brier_score, (int, float))
        or not math.isfinite(float(maximum_segment_brier_score))
        or not 0.0 < float(maximum_segment_brier_score) <= 1.0
    ):
        raise ValueError("maximum_segment_brier_score must be in (0, 1]")
    if max_claimed_edge is not None and (
        isinstance(max_claimed_edge, bool)
        or not isinstance(max_claimed_edge, (int, float))
        or not math.isfinite(float(max_claimed_edge))
        or float(max_claimed_edge) <= 0.0
    ):
        raise ValueError("max_claimed_edge must be finite and positive")
    if edge_flag_threshold is not None and (
        isinstance(edge_flag_threshold, bool)
        or not isinstance(edge_flag_threshold, (int, float))
        or not math.isfinite(float(edge_flag_threshold))
        or float(edge_flag_threshold) <= 0.0
    ):
        raise ValueError("edge_flag_threshold must be finite and positive")
    if not isinstance(admit_cold_start_bands, bool):
        raise ValueError("admit_cold_start_bands must be a boolean")
    as_of = parse_utc(as_of_utc)
    history_cutoff = as_of - timedelta(hours=float(result_available_after_hours))
    candidate_pool = _eligible_candidate_picks(
        forecasts, allow_provisional=not require_calibrated_segment
    )
    candidate_block_reasons: Dict[str, List[str]] = {}

    def _mark_blocked(row: Forecast, reason: str) -> None:
        reasons = candidate_block_reasons.setdefault(row.forecast_id, [])
        if reason not in reasons:
            reasons.append(reason)

    excluded_uncalibrated_segment = 0
    if require_calibrated_segment:
        calibrated_only = []
        for row in candidate_pool:
            if (row.calibration or {}).get("sufficient_for_accas") is True:
                calibrated_only.append(row)
            else:
                excluded_uncalibrated_segment += 1
                _mark_blocked(row, "uncalibrated_segment")
        candidate_pool = calibrated_only
    excluded_segment_brier = 0
    if maximum_segment_brier_score is not None:
        max_brier = float(maximum_segment_brier_score)
        skilled_only = []
        for row in candidate_pool:
            brier = (row.calibration or {}).get("brier_score")
            if (
                isinstance(brier, (int, float))
                and not isinstance(brier, bool)
                and math.isfinite(float(brier))
                and float(brier) >= max_brier
            ):
                excluded_segment_brier += 1
                _mark_blocked(row, "segment_brier_above_max")
                continue
            skilled_only.append(row)
        candidate_pool = skilled_only
    if require_point_in_time_price:
        scoped_candidates = []
        for row in candidate_pool:
            if not _same_historical_scope(row) or row.book is None:
                _mark_blocked(row, "missing_point_in_time_price")
                continue
            try:
                if parse_utc(row.book.observed_utc) > as_of:
                    _mark_blocked(row, "post_as_of_price")
                    continue
            except (TypeError, ValueError):
                _mark_blocked(row, "invalid_price_timestamp")
                continue
            scoped_candidates.append(row)
    else:
        scoped_candidates = candidate_pool
    excluded_no_named_book_quote = 0
    if require_named_book_quote:
        named_book_only = []
        for row in scoped_candidates:
            if _is_named_book_priced(row):
                named_book_only.append(row)
            else:
                excluded_no_named_book_quote += 1
                _mark_blocked(row, "not_named_book_quote")
        scoped_candidates = named_book_only
    if require_positive_expected_value:
        candidates = []
        for row in scoped_candidates:
            if float(row.calibrated_probability) * float(row.decimal_price) > 1.0:
                candidates.append(row)
            else:
                _mark_blocked(row, "non_positive_expected_value")
    else:
        candidates = scoped_candidates
    positive_ev_count = len(candidates)
    excluded_below_min_probability = 0
    admitted_by_probability_override = 0
    if min_candidate_probability is not None:
        min_prob = float(min_candidate_probability)
        prob_eligible = []
        for row in candidates:
            floor = normalized_overrides.get(
                (
                    str(getattr(row.league, "value", row.league)).strip().upper(),
                    str(getattr(row.market, "value", row.market)).strip().lower(),
                ),
                min_prob,
            )
            # An override may only relax its own cell's floor, never tighten
            # the global one or dip below the lowest calibration band.
            floor = max(0.50, min(floor, min_prob))
            if float(row.calibrated_probability) >= floor:
                prob_eligible.append(row)
                if floor < min_prob and float(row.calibrated_probability) < min_prob:
                    admitted_by_probability_override += 1
            else:
                excluded_below_min_probability += 1
                _mark_blocked(row, "below_min_leg_probability")
        candidates = prob_eligible
    excluded_below_min_odds = 0
    if min_candidate_odds is not None:
        min_odds = float(min_candidate_odds)
        odds_eligible = []
        for row in candidates:
            if float(row.decimal_price) >= min_odds:
                odds_eligible.append(row)
            else:
                excluded_below_min_odds += 1
                _mark_blocked(row, "below_min_leg_odds")
        candidates = odds_eligible
    excluded_implausible_edge = 0
    if max_claimed_edge is not None:
        edge_cap = float(max_claimed_edge)
        plausible_only = []
        for row in candidates:
            if float(row.calibrated_probability) * float(row.decimal_price) - 1.0 <= edge_cap:
                plausible_only.append(row)
            else:
                excluded_implausible_edge += 1
                _mark_blocked(row, "implausible_claimed_edge")
        candidates = plausible_only
    excluded_away_back_to_back = 0
    if exclude_away_back_to_back:
        rest_eligible = []
        for row in candidates:
            if not _is_away_back_to_back_selection(row):
                rest_eligible.append(row)
            else:
                excluded_away_back_to_back += 1
                _mark_blocked(row, "away_back_to_back")
        candidates = rest_eligible

    valid_history: List[Forecast] = []
    segment_brier_sums: Dict[Tuple[str, str, str, str], float] = {}
    segment_brier_counts: Dict[Tuple[str, str, str, str], int] = {}
    paired_by_segment_wager: Dict[
        Tuple[str, str, str, str, str, str, str], Tuple[float, float, Tuple[int, float]]
    ] = {}

    def _record_paired_observation(forecast: Forecast, probability: float, y: float) -> None:
        book_prob = _implied_book_probability(forecast)
        if book_prob is None:
            return
        # Key paired Model-vs-Book Brier by (league, market, period,
        # source, calibration_version) so content-addressed model
        # upgrades do not inherit stale verdicts from retired surfaces,
        # and deduplicate alternate lines preferring main_line=True then
        # latest observed_utc deterministically.
        cal_ver = forecast.calibration_version or ""
        paired_seg_key = (
            forecast.league,
            forecast.market,
            forecast.period,
            forecast.source,
            cal_ver,
        )
        seg_wager_key = (*paired_seg_key, forecast.game_id, forecast.selection)
        is_main = 1 if (forecast.book is not None and forecast.book.main_line is True) else 0
        obs_ts = float("-inf")
        if forecast.book is not None and forecast.book.observed_utc:
            try:
                obs_ts = parse_utc(forecast.book.observed_utc).timestamp()
            except (TypeError, ValueError):
                obs_ts = float("-inf")
        priority = (is_main, obs_ts)
        prev_entry = paired_by_segment_wager.get(seg_wager_key)
        if prev_entry is None or priority > prev_entry[2]:
            paired_by_segment_wager[seg_wager_key] = (
                (float(probability) - y) ** 2,
                (book_prob - y) ** 2,
                priority,
            )

    for forecast in historical_forecasts:
        outcome = forecast.outcome
        probability = forecast.calibrated_probability
        if (
            outcome not in {"win", "loss", "push"}
            or probability is None
            or isinstance(probability, bool)
            or not isinstance(probability, (int, float))
            or not math.isfinite(probability)
            or not 0.0 < probability <= 1.0
            or not _same_historical_scope(forecast)
        ):
            continue
        try:
            price = forecast.decimal_price
        except (OverflowError, TypeError, ValueError):
            continue
        if (
            price is None
            or isinstance(price, bool)
            or not isinstance(price, (int, float))
            or not math.isfinite(price)
            or price <= 1.0
        ):
            continue
        try:
            if parse_utc(forecast.scheduled_utc) > history_cutoff:
                continue
        except (TypeError, ValueError):
            continue
        valid_history.append(forecast)
        if outcome in {"win", "loss"}:
            seg_key = (
                forecast.league,
                forecast.market,
                forecast.period,
                forecast.source,
            )
            y = 1.0 if outcome == "win" else 0.0
            segment_brier_sums[seg_key] = segment_brier_sums.get(seg_key, 0.0) + (
                float(probability) - y
            ) ** 2
            segment_brier_counts[seg_key] = segment_brier_counts.get(seg_key, 0) + 1
            _record_paired_observation(forecast, float(probability), y)

    # Union walk-forward prequential records into paired Model-vs-Book Brier
    # (same point-in-time and result-availability rules) so content-addressed
    # calibration_version upgrades are immediately vetted on their full
    # walk-forward book-quoted history instead of seeing n=0 on day 1.
    for forecast in paired_history:
        outcome = forecast.outcome
        probability = forecast.calibrated_probability
        if (
            outcome not in {"win", "loss"}
            or probability is None
            or isinstance(probability, bool)
            or not isinstance(probability, (int, float))
            or not math.isfinite(probability)
            or not 0.0 < probability <= 1.0
            or not _same_historical_scope(forecast)
        ):
            continue
        try:
            if parse_utc(forecast.scheduled_utc) > history_cutoff:
                continue
        except (TypeError, ValueError):
            continue
        y = 1.0 if outcome == "win" else 0.0
        _record_paired_observation(forecast, float(probability), y)

    empirical_segment_brier: Dict[Tuple[str, str, str, str], float] = {
        seg_key: segment_brier_sums[seg_key] / count
        for seg_key, count in segment_brier_counts.items()
        if count >= 5
    }
    paired_segment_entries: Dict[
        Tuple[str, str, str, str, str], List[Tuple[float, float]]
    ] = {}
    for seg_wager_key, (mod_sq, book_sq, _priority) in paired_by_segment_wager.items():
        paired_seg_key = seg_wager_key[:5]
        paired_segment_entries.setdefault(paired_seg_key, []).append((mod_sq, book_sq))
    segment_book_brier: Dict[Tuple[str, str, str, str, str], Dict[str, Any]] = {}
    for paired_seg_key, entries in paired_segment_entries.items():
        if not entries:
            continue
        segment_book_brier[paired_seg_key] = summarize_paired_book_brier(
            entries,
            min_edge=float(min_book_brier_edge),
            require_se_margin=require_book_brier_se_margin,
            se_cap=book_brier_se_cap,
        )
    excluded_worse_than_book_brier = 0
    if require_model_beats_book_brier:
        book_beating_candidates = []
        verdict_field = (
            "non_inferior_to_book" if allow_book_brier_non_inferior else "beats_book"
        )
        for row in candidates:
            paired_seg_key = (
                row.league,
                row.market,
                row.period,
                row.source,
                row.calibration_version or "",
            )
            comparison = segment_book_brier.get(paired_seg_key)
            if (
                comparison is not None
                and comparison["n"] >= min_book_brier_samples
                and not comparison[verdict_field]
            ):
                excluded_worse_than_book_brier += 1
                _mark_blocked(row, "worse_than_book_brier")
                continue
            book_beating_candidates.append(row)
        candidates = book_beating_candidates

    historical_by_wager: Dict[Tuple[str, str, str, str, str], Forecast] = {}
    allow_provisional_history = not require_calibrated_segment
    for forecast in valid_history:
        if roi_history_eligible_only:
            elig = forecast.eligibility or {}
            if elig.get("acca_eligible") is not True and not (
                allow_provisional_history and is_provisional_sample_only(forecast)
            ):
                continue
        # Deduplicate across alternate lines on the same fixture/market/period/selection
        # so multi-line captures on one game cannot multiply correlated counts in band_stats.
        wager_key = _market_selection_leg_key(
            forecast.league,
            forecast.game_id,
            forecast.market,
            forecast.period,
            forecast.selection,
        )
        previous = historical_by_wager.get(wager_key)
        if previous is None or _history_canonical_rank(
            forecast, empirical_segment_brier
        ) < _history_canonical_rank(previous, empirical_segment_brier):
            historical_by_wager[wager_key] = forecast

    def _roi_band_key(row: Forecast, prob: float, decimal_price: float) -> Tuple[str, ...]:
        if roi_band_granularity == "market_period":
            return (row.league, row.market, row.period)
        return (
            row.league,
            row.market,
            row.period,
            row.source,
            _probability_band(prob),
            _odds_band(decimal_price),
        )

    league_stats: Dict[str, dict] = {}
    market_stats: Dict[Tuple[str, str], dict] = {}
    model_stats: Dict[Tuple[str, str, str, str], dict] = {}
    band_stats: Dict[Tuple[str, ...], dict] = {}
    historical_count = 0
    for forecast in historical_by_wager.values():
        probability = float(forecast.calibrated_probability)
        price = float(forecast.decimal_price)
        age_days = max(
            0.0,
            (as_of - parse_utc(forecast.scheduled_utc)).total_seconds() / 86400.0,
        )
        recency_weight = math.exp(-math.log(2.0) * age_days / float(half_life_days))
        if recency_weight <= 0.0:
            continue
        outcome = str(forecast.outcome)
        market_key = (forecast.league, forecast.market)
        model_key = (*market_key, forecast.period, forecast.source)
        band_key = _roi_band_key(forecast, probability, price)
        _record_roi(
            league_stats.setdefault(forecast.league, _roi_stats()),
            outcome,
            price,
            recency_weight,
        )
        _record_roi(market_stats.setdefault(market_key, _roi_stats()), outcome, price, recency_weight)
        _record_roi(model_stats.setdefault(model_key, _roi_stats()), outcome, price, recency_weight)
        _record_roi(band_stats.setdefault(band_key, _roi_stats()), outcome, price, recency_weight)
        historical_count += 1

    league_roi = {league: _roi(stats) for league, stats in league_stats.items()}
    market_roi: Dict[Tuple[str, str], float | None] = {}
    for key, stats in market_stats.items():
        market_roi[key] = _shrink_roi(stats, league_roi.get(key[0]), float(prior_strength))
    model_roi: Dict[Tuple[str, str, str, str], float | None] = {}
    for key, stats in model_stats.items():
        model_roi[key] = _shrink_roi(
            stats,
            market_roi.get((key[0], key[1]), league_roi.get(key[0])),
            float(prior_strength),
        )

    candidate_groups: Dict[Tuple[str, ...], List[Forecast]] = {}
    for forecast in candidates:
        band_key = _roi_band_key(
            forecast,
            float(forecast.calibrated_probability),
            float(forecast.decimal_price),
        )
        candidate_groups.setdefault(band_key, []).append(forecast)

    qualifying: List[Forecast] = []
    band_reports = []
    candidate_band_details = {}
    for band_key, rows in sorted(candidate_groups.items()):
        if roi_band_granularity == "market_period":
            league, market, period = band_key
            source = "all"
            probability_band = "all"
            price_band = "all"
            parent_roi = market_roi.get((league, market), league_roi.get(league))
        else:
            league, market, period, source, probability_band, price_band = band_key
            parent_roi = model_roi.get(
                (league, market, period, source),
                market_roi.get((league, market), league_roi.get(league)),
            )
        stats = band_stats.get(band_key, _roi_stats())
        weighted_roi = _roi(stats)
        raw_roi = _observed_roi(stats)
        adjusted_roi = (
            _shrink_roi(stats, parent_roi, float(prior_strength))
            if stats["count"]
            else None
        )
        cold_start = (
            admit_cold_start_bands
            and historical_count == 0
            and stats["count"] == 0
        )
        min_adj_roi = float(minimum_adjusted_roi)
        qualifies = cold_start or (
            stats["count"] >= minimum_historical_picks_for_band
            and weighted_roi is not None
            and weighted_roi > 0.0
            and adjusted_roi is not None
            and (adjusted_roi >= min_adj_roi if min_adj_roi > 0.0 else adjusted_roi > 0.0)
        )
        band_block_reason: Optional[str] = None
        if not qualifies:
            if stats["count"] < minimum_historical_picks_for_band:
                band_block_reason = "roi_band_insufficient_history"
            elif weighted_roi is None or weighted_roi <= 0.0:
                band_block_reason = "roi_band_negative_weighted_roi"
            else:
                band_block_reason = "roi_band_below_adjusted_roi"
        qualifying_rows = [
            row
            for row in rows
            if qualifies
            and (
                not require_positive_expected_value
                or float(row.calibrated_probability) * float(row.decimal_price) > 1.0
            )
        ]
        if band_block_reason is not None:
            for row in rows:
                _mark_blocked(row, band_block_reason)
        qualifying.extend(qualifying_rows)
        details = {
            "league": league,
            "market": market,
            "period": period,
            "model": source,
            "probability_band": probability_band,
            "individual_odds_band": price_band,
            "granularity": roi_band_granularity,
            "candidate_pick_count": len(rows),
            "qualified_candidate_pick_count": sum(
                not require_positive_expected_value
                or float(row.calibrated_probability) * float(row.decimal_price) > 1.0
                for row in rows
            ) if qualifies else 0,
            "historical_pick_count": stats["count"],
            "wins": stats["wins"],
            "losses": stats["losses"],
            "pushes": stats["pushes"],
            "raw_stake": round(stats["raw_stake"], 6),
            "raw_profit_units": round(stats["raw_profit"], 6),
            "weighted_history_stake": round(stats["weighted_stake"], 6),
            "recency_weighted_profit_units": round(stats["weighted_profit"], 6),
            "observed_roi": round(raw_roi, 6) if raw_roi is not None else None,
            "recency_weighted_roi": (
                round(weighted_roi, 6) if weighted_roi is not None else None
            ),
            "parent_roi": round(parent_roi, 6) if parent_roi is not None else None,
            "adjusted_roi": round(adjusted_roi, 6) if adjusted_roi is not None else None,
            "qualifies": qualifies,
            "qualification_basis": (
                "cold_start_no_settled_history"
                if cold_start
                else "measured_positive_recency_weighted_and_adjusted_roi"
                if qualifies
                else "rejected"
            ),
        }
        band_reports.append(details)
        for row in rows:
            row_details = dict(details)
            ev = float(row.calibrated_probability) * float(row.decimal_price) - 1.0
            row_details["expected_value_per_unit"] = round(ev, 6)
            if edge_flag_threshold is not None:
                row_details["edge_flag_threshold"] = float(edge_flag_threshold)
                row_details["edge_implausible"] = ev > float(edge_flag_threshold)
            row_details["qualifies"] = row in qualifying_rows
            candidate_band_details[row.forecast_id] = row_details

    qualifying_band_count = sum(
        row["qualified_candidate_pick_count"] > 0 for row in band_reports
    )
    summary = {
        "policy": (
            "priced_positive_expected_value_positive_roi_bands"
            if require_positive_expected_value or require_point_in_time_price
            else "adaptive_recency_weighted_positive_individual_pick_roi_bands"
        ),
        "decision_rule": (
            "minimum_settled_picks_and_positive_recency_weighted_band_roi_and_"
            "positive_shrinkage_adjusted_roi_and_positive_calibrated_expected_value"
            if require_positive_expected_value
            else "minimum_settled_picks_and_positive_recency_weighted_band_roi_"
            "and_positive_shrinkage_adjusted_roi"
        ),
        "history_source": history_source,
        "as_of_utc": as_of_utc,
        "prior_hierarchy": "model_source_period_then_market_then_league",
        "performance_basis": "settled_individual_picks_only_not_acca_outcomes",
        "stake_policy": "flat_one_unit_per_priced_pick_with_pushes_in_roi_denominator",
        "probability_bands": [
            "<0.50",
            "0.50-<0.60",
            "0.60-<0.70",
            "0.70-<0.80",
            "0.80-<0.90",
            "0.90-1.00",
        ],
        "individual_odds_bands": ["1.00-<1.20", "1.20-<1.50", "1.50-<2.00", "2.00+"],
        "half_life_days": float(half_life_days),
        "prior_strength_effective_picks": float(prior_strength),
        "result_available_after_hours": float(result_available_after_hours),
        "minimum_historical_pick_count_for_band": minimum_historical_picks_for_band,
        "minimum_adjusted_roi": float(minimum_adjusted_roi),
        "require_positive_expected_value": require_positive_expected_value,
        "require_point_in_time_price": require_point_in_time_price,
        "require_named_book_quote": require_named_book_quote,
        "excluded_no_named_book_quote_count": excluded_no_named_book_quote,
        "require_calibrated_segment": require_calibrated_segment,
        "excluded_uncalibrated_segment_count": excluded_uncalibrated_segment,
        "maximum_segment_brier_score": (
            float(maximum_segment_brier_score)
            if maximum_segment_brier_score is not None
            else None
        ),
        "excluded_segment_brier_count": excluded_segment_brier,
        "require_model_beats_book_brier": require_model_beats_book_brier,
        "min_book_brier_samples": min_book_brier_samples,
        "min_book_brier_edge": float(min_book_brier_edge),
        "require_book_brier_se_margin": require_book_brier_se_margin,
        "allow_book_brier_non_inferior": allow_book_brier_non_inferior,
        "book_brier_se_cap": (
            float(book_brier_se_cap) if book_brier_se_cap is not None else None
        ),
        "roi_band_granularity": roi_band_granularity,
        "roi_history_eligible_only": roi_history_eligible_only,
        "min_candidate_probability": (
            float(min_candidate_probability)
            if min_candidate_probability is not None
            else None
        ),
        "excluded_below_min_probability_count": excluded_below_min_probability,
        "min_candidate_probability_overrides": {
            f"{ov_league}|{ov_market}": ov_floor
            for (ov_league, ov_market), ov_floor in sorted(normalized_overrides.items())
        },
        "admitted_by_probability_override_count": admitted_by_probability_override,
        "min_candidate_odds": (
            float(min_candidate_odds) if min_candidate_odds is not None else None
        ),
        "excluded_below_min_odds_count": excluded_below_min_odds,
        "excluded_worse_than_book_brier_count": excluded_worse_than_book_brier,
        "segment_book_brier": {
            (f"{lg}:{mkt}:{per}:{src}:{cal_ver}" if cal_ver else f"{lg}:{mkt}:{per}:{src}"): stats
            for (lg, mkt, per, src, cal_ver), stats in sorted(segment_book_brier.items())
        },
        "exclude_away_back_to_back": exclude_away_back_to_back,
        "excluded_away_back_to_back_count": excluded_away_back_to_back,
        "max_claimed_edge": (
            float(max_claimed_edge) if max_claimed_edge is not None else None
        ),
        "excluded_implausible_edge_count": excluded_implausible_edge,
        "edge_flag_threshold": (
            float(edge_flag_threshold) if edge_flag_threshold is not None else None
        ),
        "flagged_implausible_edge_count": (
            sum(
                bool(detail.get("edge_implausible"))
                for detail in candidate_band_details.values()
            )
            if edge_flag_threshold is not None
            else 0
        ),
        "cold_start_admission": {
            "enabled": admit_cold_start_bands,
            "applies_when_lane_settled_pick_count_is_zero": True,
            "admitted_band_count": sum(
                row.get("qualification_basis") == "cold_start_no_settled_history"
                for row in band_reports
            ),
            "applied_this_run": admit_cold_start_bands and historical_count == 0,
        },
        "candidate_pool_pick_count": len(candidate_pool),
        "candidate_with_point_in_time_price_count": len(scoped_candidates),
        "candidate_positive_expected_value_count": positive_ev_count,
        "historical_unique_pick_count": historical_count,
        "league_recency_weighted_roi": {
            league: round(roi, 6) if roi is not None else None
            for league, roi in sorted(league_roi.items())
        },
        "candidate_pick_count": len(candidates),
        "candidate_band_count": len(candidate_groups),
        "qualifying_band_count": qualifying_band_count,
        "qualifying_pick_count": len(qualifying),
        "bands": band_reports,
        "candidate_band_details": candidate_band_details,
        "candidate_block_reasons": candidate_block_reasons,
        "status": (
            "no_calibrated_skill_candidates"
            if not candidate_pool and excluded_segment_brier > 0
            else "no_calibrated_segment_candidates"
            if not candidate_pool and excluded_uncalibrated_segment > 0
            else "no_eligible_candidate_picks"
            if not candidate_pool
            else "no_point_in_time_priced_candidates"
            if not scoped_candidates
            else "no_book_beating_segment_candidates"
            if not candidates and excluded_worse_than_book_brier > 0
            else "no_rest_eligible_candidates"
            if not candidates and excluded_away_back_to_back > 0
            else "no_plausible_edge_candidates"
            if not candidates and excluded_implausible_edge > 0
            else "no_candidate_picks_meeting_min_odds"
            if not candidates and excluded_below_min_odds > 0
            else "no_candidate_picks_meeting_min_probability"
            if not candidates and excluded_below_min_probability > 0
            else "no_positive_expected_value_candidates"
            if not candidates
            else "applied_cold_start_no_settled_history"
            if not historical_count and qualifying
            else "no_settled_historical_picks"
            if not historical_count
            else "applied"
            if qualifying
            else "no_positive_historical_roi_band"
        ),
    }
    return sorted(qualifying, key=_candidate_rank), summary

def _neighbors(state: Tuple[int, ...], population: int) -> Iterable[Tuple[int, ...]]:
    for position in range(len(state)):
        candidate = list(state)
        candidate[position] += 1
        if candidate[position] >= population:
            continue
        if position + 1 < len(state) and candidate[position] >= candidate[position + 1]:
            continue
        yield tuple(candidate)


def _wager_leg_key(
    league: str,
    game_id: str,
    market: str,
    period: str,
    selection: str,
    line: float | None,
) -> Tuple[str, str, str, str, str, str]:
    return (
        league,
        game_id,
        market,
        period,
        selection,
        "" if line is None else float(line).hex(),
    )


def _market_selection_leg_key(
    league: str,
    game_id: str,
    market: str,
    period: str,
    selection: str,
) -> Tuple[str, str, str, str, str]:
    """Wager identity ignoring ``line`` so alternate lines collapse together."""
    return (league, game_id, market, period, selection)


def _conflicting_game_side_key(
    league: str, game_id: str, market: str, selection: str
) -> Tuple[str, str, str] | None:
    """Return the opposing directional commitment on the same fixture, if any."""

    sel = str(selection or "").lower()
    mkt = str(market or "").lower()
    if mkt in {"moneyline", "spread"}:
        if sel == "home":
            return (league, game_id, "side:away")
        if sel == "away":
            return (league, game_id, "side:home")
    elif mkt == "total":
        if sel == "over":
            return (league, game_id, "total:under")
        if sel == "under":
            return (league, game_id, "total:over")
    return None


def _committed_game_side_key(
    league: str, game_id: str, market: str, selection: str
) -> Tuple[str, str, str] | None:
    sel = str(selection or "").lower()
    mkt = str(market or "").lower()
    if mkt in {"moneyline", "spread"} and sel in {"home", "away"}:
        return (league, game_id, f"side:{sel}")
    if mkt == "total" and sel in {"over", "under"}:
        return (league, game_id, f"total:{sel}")
    return None


class _DescendingIdKey:
    """Wrapper reversing tuple comparison so smaller IDs win ties in a min-heap."""

    __slots__ = ("value",)

    def __init__(self, value: Tuple[str, ...]) -> None:
        self.value = value

    def __lt__(self, other: "_DescendingIdKey") -> bool:
        return self.value > other.value

    def __eq__(self, other: object) -> bool:
        return isinstance(other, _DescendingIdKey) and self.value == other.value


def _build_ticket_dict(
    selected: Sequence[Forecast],
    *,
    rank: int,
    ranking_metric: str,
    ranking_score: float,
    price_weight: Optional[float],
    allow_provisional: bool,
    edge_flag_threshold: Optional[float],
) -> dict:
    joint = math.exp(
        sum(math.log(float(row.calibrated_probability)) for row in selected)
    )
    decimal_odds = math.prod(float(row.decimal_price) for row in selected)
    leg_ids = [row.forecast_id for row in selected]
    provisional_leg_count = sum(is_provisional_sample_only(row) for row in selected)
    provisional_gate_bypassed = allow_provisional and provisional_leg_count > 0
    leg_dicts: List[dict] = []
    flagged_count = 0
    for row in selected:
        leg_dict = row.to_dict()
        if edge_flag_threshold is not None:
            leg_ev = (
                float(row.calibrated_probability) * float(row.decimal_price) - 1.0
            )
            implausible = leg_ev > float(edge_flag_threshold)
            leg_dict["claimed_edge"] = round(leg_ev, 6)
            leg_dict["edge_implausible"] = implausible
            if implausible:
                flagged_count += 1
        leg_dicts.append(leg_dict)
    ticket = {
        "acca_id": hashlib.sha256("|".join(leg_ids).encode()).hexdigest()[:20],
        "rank": rank,
        "provisional_sample_gate_bypassed": provisional_gate_bypassed,
        "provisional_leg_count": provisional_leg_count,
        "legs": leg_dicts,
        "leg_count": len(selected),
        "estimated_joint_win_probability": round(joint, 8),
        "combined_decimal_odds": round(decimal_odds, 4),
        "bookmaker_implied_probability": round(1 / decimal_odds, 8),
        "estimated_ev_per_unit": round(joint * decimal_odds - 1, 8),
        "ranking_metric": ranking_metric,
        "ranking_price_weight": (
            None if ranking_metric == RANKING_METRIC_KELLY else price_weight
        ),
        "ranking_score": round(ranking_score, 8),
        "ranking_status": (
            "paper_only_provisional_sample_gate_bypassed"
            if provisional_gate_bypassed
            else "paper_only_strict_gates_passed"
            if allow_provisional
            else "highest_estimated_not_guaranteed"
        ),
        "dependence": {
            "same_game_legs": "prohibited",
            "cross_game_model": "conditional_independence",
            "limitation": (
                "Shared league, weather, scheduling, or other latent "
                "dependence is not estimated; no same-game parlay is built."
            ),
        },
    }
    if ranking_metric == RANKING_METRIC_KELLY and decimal_odds > 1.0:
        ticket["kelly_fraction"] = round(
            max((joint * decimal_odds - 1.0) / (decimal_odds - 1.0), 0.0), 8
        )
    if edge_flag_threshold is not None:
        ticket["edge_flag_threshold"] = float(edge_flag_threshold)
        ticket["edge_implausible_leg_count"] = flagged_count
        ticket["edge_implausible"] = flagged_count > 0
    return ticket


def _exact_variable_accas(
    forecasts: Iterable[Forecast],
    *,
    min_legs: int,
    max_legs: int,
    limit: int,
    allow_provisional: bool,
    min_leg_odds: Optional[float],
    max_leg_odds: Optional[float],
    min_leg_probability: Optional[float],
    price_weight: Optional[float],
    min_combined_odds: Optional[float],
    max_combined_odds: Optional[float],
    ranking_metric: str,
    max_claimed_edge: Optional[float],
    edge_flag_threshold: Optional[float],
) -> List[dict]:
    """Exact sorted-price branch-and-bound acca search over ``min_legs..max_legs``.

    Keeps one best row per ``(league, game_id, market, period, selection)``
    (avoiding alternate-line combinatorics while preserving distinct markets
    per fixture so heavy moneyline favourites do not starve ``min_combined_odds``)
    and enforces strictly distinct ``(league, game_id)`` inside every ticket.
    """
    effective_price_weight = (
        TICKET_RANKING_PRICE_WEIGHT if price_weight is None else float(price_weight)
    )
    eligible = _eligible_candidate_picks(
        forecasts,
        allow_provisional=allow_provisional,
        min_leg_odds=min_leg_odds,
        max_leg_odds=max_leg_odds,
        min_leg_probability=min_leg_probability,
    )
    by_market_sel: Dict[Tuple[str, str, str, str, str], Tuple[tuple, Forecast]] = {}
    for row in eligible:
        prob = float(row.calibrated_probability)
        price = float(row.decimal_price)
        ev = prob * price - 1.0
        if ranking_metric == RANKING_METRIC_KELLY and ev <= 0.0:
            continue
        if max_claimed_edge is not None and ev > float(max_claimed_edge):
            continue
        single_score = (
            kelly_log_growth(prob, price)
            if ranking_metric == RANKING_METRIC_KELLY
            else _ticket_ranking_score(row, price_weight=effective_price_weight)
        )
        if not math.isfinite(single_score):
            continue
        is_main = bool(getattr(row.book, "main_line", True)) if row.book is not None else False
        order_key = (-single_score, 0 if is_main else 1, _candidate_rank(row))
        mkey = _market_selection_leg_key(
            row.league, row.game_id, row.market, row.period, row.selection
        )
        prev = by_market_sel.get(mkey)
        if prev is None or order_key < prev[0]:
            by_market_sel[mkey] = (order_key, row)

    if not by_market_sel:
        return []

    scored_rows: List[Tuple[float, float, Forecast]] = []
    for order_key, row in by_market_sel.values():
        scored_rows.append((float(row.decimal_price), -order_key[0], row))
    # Sort ascending by price for tight bisect/break bounds on combined odds.
    scored_rows.sort(
        key=lambda item: (
            item[0],
            -item[1],
            item[2].league,
            item[2].game_id,
            item[2].forecast_id,
        )
    )
    n = len(scored_rows)
    if n < min_legs:
        return []
    distinct_games = len({(item[2].league, item[2].game_id) for item in scored_rows})
    effective_max_legs = min(max_legs, distinct_games)
    if effective_max_legs < min_legs:
        return []

    prices = [item[0] for item in scored_rows]
    single_scores = [item[1] for item in scored_rows]
    rows = [item[2] for item in scored_rows]
    probs = [float(r.calibrated_probability) for r in rows]
    log_probs = [math.log(p) for p in probs]
    log_prices = [math.log(o) for o in prices]
    game_keys = [(r.league, r.game_id) for r in rows]
    game_ids = [r.game_id for r in rows]
    forecast_ids = [r.forecast_id for r in rows]
    min_o = None if min_combined_odds is None else float(min_combined_odds)
    max_o = None if max_combined_odds is None else float(max_combined_odds)
    eps = 1e-12

    # Iterative max-segment tree over probabilities for exact right-to-left
    # Pareto last-leg scanning. Both ``kelly_log_growth`` (for p*O > 1) and
    # ``probability_price_blend`` (for 0 <= w <= 1) increase monotonically in
    # both probability and price, so inside a sorted price window [lo, hi) any
    # legal leg at higher price dominates strictly lower-probability legs to its
    # left. Crucially, legs whose fixture collides with the prefix are stepped
    # over WITHOUT raising the dominance threshold, keeping multi-market boards
    # 100% exact while cutting 390-row 3-leg search from ~45s to <1s.
    use_frontier = ranking_metric == RANKING_METRIC_KELLY or (
        0.0 <= effective_price_weight <= 1.0
    )
    strict_price_monotone = (
        ranking_metric == RANKING_METRIC_KELLY or effective_price_weight > 0.0
    )
    tree_size = 1
    while tree_size < n:
        tree_size <<= 1
    prob_tree = [-1.0] * (2 * tree_size)
    prob_tree[tree_size : tree_size + n] = probs
    for node in range(tree_size - 1, 0, -1):
        left_v = prob_tree[2 * node]
        right_v = prob_tree[2 * node + 1]
        prob_tree[node] = left_v if left_v >= right_v else right_v
    suffix_max_prob = [0.0] * n
    running_max = 0.0
    for idx in range(n - 1, -1, -1):
        if probs[idx] > running_max:
            running_max = probs[idx]
        suffix_max_prob[idx] = running_max

    def _rightmost_ge(lo: int, hi_incl: int, threshold: float) -> int:
        if hi_incl < lo:
            return -1
        left = lo + tree_size
        right = hi_incl + tree_size + 1
        cover_left: List[int] = []
        cover_right: List[int] = []
        while left < right:
            if left & 1:
                cover_left.append(left)
                left += 1
            if right & 1:
                right -= 1
                cover_right.append(right)
            left >>= 1
            right >>= 1
        for node in cover_right:
            if prob_tree[node] >= threshold:
                while node < tree_size:
                    rc = 2 * node + 1
                    node = rc if prob_tree[rc] >= threshold else 2 * node
                idx = node - tree_size
                return idx if idx < n else -1
        for node in reversed(cover_left):
            if prob_tree[node] >= threshold:
                while node < tree_size:
                    rc = 2 * node + 1
                    node = rc if prob_tree[rc] >= threshold else 2 * node
                idx = node - tree_size
                return idx if idx < n else -1
        return -1

    same_value: Dict[Tuple[float, float], List[int]] = {}
    if use_frontier and limit == 1 and strict_price_monotone:
        for idx in range(n):
            same_value.setdefault((probs[idx], prices[idx]), []).append(idx)
        for members in same_value.values():
            if len(members) > 1:
                members.sort(
                    key=lambda idx: (
                        -single_scores[idx],
                        game_ids[idx],
                        forecast_ids[idx],
                    )
                )

    top_heap: List[Tuple[float, float, _DescendingIdKey, Tuple[int, ...]]] = []

    def _consider(indices: Tuple[int, ...], joint_p: float, combined_o: float) -> bool:
        if min_o is not None and combined_o < min_o:
            return False
        if max_o is not None and combined_o > max_o:
            return False
        if ranking_metric == RANKING_METRIC_KELLY:
            score = kelly_log_growth(joint_p, combined_o)
            if not math.isfinite(score):
                return False
        else:
            score = sum(
                (1.0 - effective_price_weight) * log_probs[idx]
                + effective_price_weight * log_prices[idx]
                for idx in indices
            )
        if len(top_heap) >= limit and score < top_heap[0][0]:
            return True
        ordered = tuple(
            sorted(
                indices,
                key=lambda idx: (
                    -single_scores[idx],
                    game_ids[idx],
                    forecast_ids[idx],
                ),
            )
        )
        id_key = _DescendingIdKey(tuple(forecast_ids[idx] for idx in ordered))
        entry = (score, joint_p, id_key, ordered)
        if len(top_heap) < limit:
            heapq.heappush(top_heap, entry)
        elif entry[:3] > top_heap[0][:3]:
            heapq.heapreplace(top_heap, entry)
        return True

    def _last_range(start: int, prod_o: float) -> Tuple[int, int]:
        lo = start
        if min_o is not None:
            target_lo = (min_o / prod_o) * (1.0 - eps)
            lo = max(start, bisect.bisect_left(prices, target_lo, start, n))
        if max_o is not None:
            target_hi = (max_o / prod_o) * (1.0 + eps)
            hi = bisect.bisect_right(prices, target_hi, lo, n)
        else:
            hi = n
        return lo, hi

    def _scan_last_leg(
        lo: int,
        hi: int,
        prefix: Tuple[int, ...],
        prod_p: float,
        prod_o: float,
        used_games: set[Tuple[str, str]],
    ) -> None:
        if lo >= hi:
            return
        if not use_frontier:
            for idx in range(lo, hi):
                if game_keys[idx] in used_games:
                    continue
                _consider((*prefix, idx), prod_p * probs[idx], prod_o * prices[idx])
            return
        cursor = hi - 1
        # Exact O(1) prefix upper-bound prune: since g*(P, O) rises strictly in
        # both P and O, no leg in [lo, hi) can beat the current worst top-limit
        # ticket if even the best possible (suffix_max_prob[lo], max_window_o)
        # falls strictly below top_heap[0][0].
        max_window_o = prod_o * prices[cursor]
        if max_o is not None and max_window_o > max_o:
            max_window_o = max_o
        if ranking_metric == RANKING_METRIC_KELLY and len(top_heap) >= limit:
            upper_g = kelly_log_growth(prod_p * suffix_max_prob[lo], max_window_o)
            if upper_g < top_heap[0][0] - eps:
                return
        # Under Kelly, any leg with prod_p * p * max_window_o <= 1
        # has non-positive EV across the entire window [lo, hi).
        threshold = 0.0
        if ranking_metric == RANKING_METRIC_KELLY:
            if prod_p * max_window_o > 0.0:
                threshold = (1.0 / (prod_p * max_window_o)) * (1.0 - eps)
        if limit == 1 and strict_price_monotone:
            while cursor >= lo:
                idx = _rightmost_ge(lo, cursor, threshold)
                if idx < 0:
                    break
                cursor = idx - 1
                if game_keys[idx] in used_games:
                    continue
                p_c = probs[idx]
                o_c = prices[idx]
                combined_o = prod_o * o_c
                if max_o is not None and combined_o > max_o:
                    continue
                if min_o is not None and combined_o < min_o:
                    break
                members = same_value[(p_c, o_c)]
                if len(members) == 1:
                    member = idx
                else:
                    member = idx
                    for cand in members:
                        if lo <= cand < hi and game_keys[cand] not in used_games:
                            member = cand
                            break
                if _consider((*prefix, member), prod_p * p_c, combined_o):
                    threshold = math.nextafter(p_c, math.inf)
            return

        valid_top_probs: List[float] = []
        while cursor >= lo:
            idx = _rightmost_ge(lo, cursor, threshold)
            if idx < 0:
                break
            cursor = idx - 1
            if game_keys[idx] in used_games:
                continue
            p_c = probs[idx]
            o_c = prices[idx]
            combined_o = prod_o * o_c
            if max_o is not None and combined_o > max_o:
                continue
            if min_o is not None and combined_o < min_o:
                break
            if _consider((*prefix, idx), prod_p * p_c, combined_o):
                if len(valid_top_probs) < limit:
                    heapq.heappush(valid_top_probs, p_c)
                    if len(valid_top_probs) == limit and valid_top_probs[0] > threshold:
                        threshold = valid_top_probs[0]
                elif p_c > valid_top_probs[0]:
                    heapq.heapreplace(valid_top_probs, p_c)
                    if valid_top_probs[0] > threshold:
                        threshold = valid_top_probs[0]

    for target_legs in range(min_legs, effective_max_legs + 1):
        if target_legs == 2:
            for i in range(n - 1):
                oi = prices[i]
                if max_o is not None and oi * prices[i + 1] > max_o * (1.0 + eps):
                    break
                if min_o is not None and oi * prices[n - 1] < min_o * (1.0 - eps):
                    continue
                pi = probs[i]
                lo, hi = _last_range(i + 1, oi)
                _scan_last_leg(lo, hi, (i,), pi, oi, {game_keys[i]})
        elif target_legs == 3:
            for i in range(n - 2):
                oi = prices[i]
                if (
                    max_o is not None
                    and oi * prices[i + 1] * prices[i + 2] > max_o * (1.0 + eps)
                ):
                    break
                if (
                    min_o is not None
                    and oi * prices[n - 2] * prices[n - 1] < min_o * (1.0 - eps)
                ):
                    continue
                pi = probs[i]
                gi = game_keys[i]
                for j in range(i + 1, n - 1):
                    gj = game_keys[j]
                    if gj == gi:
                        continue
                    oij = oi * prices[j]
                    if max_o is not None and oij * prices[j + 1] > max_o * (1.0 + eps):
                        break
                    if min_o is not None and oij * prices[n - 1] < min_o * (1.0 - eps):
                        continue
                    pij = pi * probs[j]
                    lo, hi = _last_range(j + 1, oij)
                    _scan_last_leg(lo, hi, (i, j), pij, oij, {gi, gj})
        else:
            # Recursive exact branch-and-bound for 4..6 legs.
            chosen_indices: List[int] = []
            used_games: set[Tuple[str, str]] = set()

            def _dfs(start: int, remaining: int, prod_p: float, prod_o: float) -> None:
                if remaining == 1:
                    lo, hi = _last_range(start, prod_o)
                    _scan_last_leg(lo, hi, tuple(chosen_indices), prod_p, prod_o, used_games)
                    return
                end = n - remaining + 1
                for idx in range(start, end):
                    if max_o is not None:
                        min_future = prod_o
                        for offset in range(remaining):
                            min_future *= prices[idx + offset]
                        if min_future > max_o * (1.0 + eps):
                            break
                    gkey = game_keys[idx]
                    if gkey in used_games:
                        continue
                    used_games.add(gkey)
                    chosen_indices.append(idx)
                    _dfs(idx + 1, remaining - 1, prod_p * probs[idx], prod_o * prices[idx])
                    chosen_indices.pop()
                    used_games.remove(gkey)

            _dfs(0, target_legs, 1.0, 1.0)

    ranked = sorted(top_heap, key=lambda item: item[:3], reverse=True)
    return [
        _build_ticket_dict(
            [rows[idx] for idx in ordered],
            rank=position,
            ranking_metric=ranking_metric,
            ranking_score=score,
            price_weight=effective_price_weight,
            allow_provisional=allow_provisional,
            edge_flag_threshold=edge_flag_threshold,
        )
        for position, (score, _joint, _id_key, ordered) in enumerate(ranked, 1)
    ]


def build_accas(
    forecasts: Iterable[Forecast],
    *,
    legs: int = 3,
    min_legs: Optional[int] = None,
    max_legs: Optional[int] = None,
    limit: int = 5,
    allow_provisional: bool = False,
    require_disjoint_legs: bool = False,
    forbid_conflicting_game_sides: bool = False,
    forbid_alt_line_reuse: bool = False,
    min_leg_odds: Optional[float] = None,
    max_leg_odds: Optional[float] = None,
    min_leg_probability: Optional[float] = None,
    price_weight: Optional[float] = None,
    min_combined_odds: Optional[float] = None,
    max_combined_odds: Optional[float] = None,
    ranking_metric: str = RANKING_METRIC_BLEND,
    max_claimed_edge: Optional[float] = None,
    edge_flag_threshold: Optional[float] = None,
) -> List[dict]:
    """Return best-ranked accas for the requested leg count or leg range.

    Supports two ranking objectives:
    - ``probability_price_blend`` (default for legacy callers & replay parity):
      additive ``(1 - w) * log p + w * log price`` over fixed ``legs``.
    - ``kelly_log_growth``: exact full-Kelly log-wealth growth ``g*(p, O)`` over
      variable ``min_legs..max_legs`` via sorted-price branch-and-bound,
      enforcing distinct fixtures per acca while allowing distinct markets on
      the same fixture to compete.

    Same-game legs remain strictly prohibited inside every acca. When
    ``require_disjoint_legs`` is true, tickets are selected greedily without
    reusing an exact wager selection; setting ``forbid_alt_line_reuse=True``
    additionally prevents reusing the same ``(league, game, market, period,
    selection)`` across accas via alternate lines.
    """
    lo_legs = legs if min_legs is None else int(min_legs)
    hi_legs = legs if max_legs is None else int(max_legs)
    if lo_legs < 2 or hi_legs > 6 or lo_legs > hi_legs:
        raise ValueError("acca legs must be between two and six with min_legs <= max_legs")
    if limit < 1 or limit > 100:
        raise ValueError("acca limit must be between one and one hundred")
    if ranking_metric not in VALID_RANKING_METRICS:
        raise ValueError(
            f"ranking_metric must be one of {sorted(VALID_RANKING_METRICS)}, got {ranking_metric!r}"
        )
    if max_claimed_edge is not None and (
        isinstance(max_claimed_edge, bool)
        or not isinstance(max_claimed_edge, (int, float))
        or not math.isfinite(float(max_claimed_edge))
        or float(max_claimed_edge) <= 0.0
    ):
        raise ValueError("max_claimed_edge must be finite and positive")
    if edge_flag_threshold is not None and (
        isinstance(edge_flag_threshold, bool)
        or not isinstance(edge_flag_threshold, (int, float))
        or not math.isfinite(float(edge_flag_threshold))
        or float(edge_flag_threshold) <= 0.0
    ):
        raise ValueError("edge_flag_threshold must be finite and positive")

    if require_disjoint_legs:
        all_forecasts = list(forecasts)
        used_leg_keys: set[Tuple[str, str, str, str, str, str]] = set()
        used_market_selection_keys: set[Tuple[str, str, str, str, str]] = set()
        used_game_sides: set[Tuple[str, str, str]] = set()
        output: List[dict] = []
        while len(output) < limit:
            remaining = [
                forecast
                for forecast in all_forecasts
                if _wager_leg_key(
                    forecast.league,
                    forecast.game_id,
                    forecast.market,
                    forecast.period,
                    forecast.selection,
                    forecast.line,
                )
                not in used_leg_keys
                and (
                    not forbid_alt_line_reuse
                    or _market_selection_leg_key(
                        forecast.league,
                        forecast.game_id,
                        forecast.market,
                        forecast.period,
                        forecast.selection,
                    )
                    not in used_market_selection_keys
                )
                and (
                    not forbid_conflicting_game_sides
                    or _conflicting_game_side_key(
                        forecast.league,
                        forecast.game_id,
                        forecast.market,
                        forecast.selection,
                    )
                    not in used_game_sides
                )
            ]
            best = build_accas(
                remaining,
                legs=hi_legs,
                min_legs=lo_legs,
                max_legs=hi_legs,
                limit=1,
                allow_provisional=allow_provisional,
                min_leg_odds=min_leg_odds,
                max_leg_odds=max_leg_odds,
                min_leg_probability=min_leg_probability,
                price_weight=price_weight,
                min_combined_odds=min_combined_odds,
                max_combined_odds=max_combined_odds,
                ranking_metric=ranking_metric,
                max_claimed_edge=max_claimed_edge,
                edge_flag_threshold=edge_flag_threshold,
            )
            if not best:
                break
            ticket = best[0]
            ticket["rank"] = len(output) + 1
            ticket["ticket_leg_reuse_policy"] = (
                "no_reused_wager_selections_or_opposing_game_sides"
                if forbid_conflicting_game_sides
                else "no_reused_wager_selections"
            )
            output.append(ticket)
            for leg in ticket["legs"]:
                used_leg_keys.add(
                    _wager_leg_key(
                        leg["league"],
                        leg["game_id"],
                        leg["market"],
                        leg["period"],
                        leg["selection"],
                        leg.get("line"),
                    )
                )
                if forbid_alt_line_reuse:
                    used_market_selection_keys.add(
                        _market_selection_leg_key(
                            leg["league"],
                            leg["game_id"],
                            leg["market"],
                            leg["period"],
                            leg["selection"],
                        )
                    )
                if forbid_conflicting_game_sides:
                    committed = _committed_game_side_key(
                        leg["league"],
                        leg["game_id"],
                        leg["market"],
                        leg["selection"],
                    )
                    if committed is not None:
                        used_game_sides.add(committed)
        return output

    if ranking_metric == RANKING_METRIC_KELLY or lo_legs != hi_legs:
        return _exact_variable_accas(
            forecasts,
            min_legs=lo_legs,
            max_legs=hi_legs,
            limit=limit,
            allow_provisional=allow_provisional,
            min_leg_odds=min_leg_odds,
            max_leg_odds=max_leg_odds,
            min_leg_probability=min_leg_probability,
            price_weight=price_weight,
            min_combined_odds=min_combined_odds,
            max_combined_odds=max_combined_odds,
            ranking_metric=ranking_metric,
            max_claimed_edge=max_claimed_edge,
            edge_flag_threshold=edge_flag_threshold,
        )

    candidates = _best_leg_per_game(
        forecasts,
        allow_provisional=allow_provisional,
        min_leg_odds=min_leg_odds,
        max_leg_odds=max_leg_odds,
        min_leg_probability=min_leg_probability,
    )
    if max_claimed_edge is not None:
        edge_cap = float(max_claimed_edge)
        candidates = [
            row
            for row in candidates
            if float(row.calibrated_probability) * float(row.decimal_price) - 1.0
            <= edge_cap
        ]
    if len(candidates) < lo_legs:
        return []
    effective_price_weight = (
        TICKET_RANKING_PRICE_WEIGHT if price_weight is None else float(price_weight)
    )
    # Enumerate in ranked order: the k-best walk below assumes candidate index
    # order is ascending cost, so the blend has to be applied before it starts.
    candidates.sort(key=lambda row: _ticket_rank(row, price_weight=effective_price_weight))
    costs = [
        -_ticket_ranking_score(row, price_weight=effective_price_weight)
        for row in candidates
    ]
    initial = tuple(range(lo_legs))
    heap: List[tuple[float, Tuple[int, ...]]] = [(sum(costs[index] for index in initial), initial)]
    visited = {initial}
    output = []
    has_odds_band = min_combined_odds is not None or max_combined_odds is not None
    popped_states = 0
    max_states = 5000 if has_odds_band else None
    while heap and len(output) < limit:
        if max_states is not None and popped_states >= max_states:
            break
        cost, state = heapq.heappop(heap)
        popped_states += 1
        selected = [candidates[index] for index in state]
        decimal_odds = math.prod(float(row.decimal_price) for row in selected)
        if not (
            (min_combined_odds is not None and decimal_odds < float(min_combined_odds))
            or (max_combined_odds is not None and decimal_odds > float(max_combined_odds))
        ):
            output.append(
                _build_ticket_dict(
                    selected,
                    rank=len(output) + 1,
                    ranking_metric=RANKING_METRIC_BLEND,
                    ranking_score=-cost,
                    price_weight=effective_price_weight,
                    allow_provisional=allow_provisional,
                    edge_flag_threshold=edge_flag_threshold,
                )
            )
        for neighbor in _neighbors(state, len(candidates)):
            if neighbor in visited:
                continue
            visited.add(neighbor)
            heapq.heappush(
                heap,
                (sum(costs[index] for index in neighbor), neighbor),
            )
    return output


__all__ = [
    "BOOK_BRIER_NON_INFERIOR_SE_CAP",
    "EDGE_FLAG_THRESHOLD",
    "MAX_CLAIMED_EDGE",
    "PAPER_ACCA_LIMIT",
    "PAPER_MAX_ACCA_LEGS",
    "PAPER_MAX_COMBINED_ODDS",
    "PAPER_MIN_ACCA_LEGS",
    "PAPER_MIN_COMBINED_ODDS",
    "PAPER_MIN_LEG_ODDS",
    "PAPER_MIN_LEG_PROBABILITY",
    "RANKING_METRIC_BLEND",
    "RANKING_METRIC_KELLY",
    "VALID_RANKING_METRICS",
    "build_accas",
    "filter_paper_candidate_picks",
    "is_provisional_sample_only",
    "kelly_log_growth",
    "summarize_paired_book_brier",
    "ticket_leg_pool",
]
