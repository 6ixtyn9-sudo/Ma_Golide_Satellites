"""Typed forecasting, evidence, grading, and calibration records."""

from __future__ import annotations

from dataclasses import dataclass, field
import hashlib
import math
import re
from typing import Any, Dict, Optional

from ingestion.models import (
    BookSnapshot,
    Game,
    Market,
    OperationalValidation,
    Period,
    PeriodKind,
    PriceProvenance,
    SourcePermission,
)

MODEL_VERSION = "team_history_empirical"

# Names that used to end in a version suffix, with the suffix they carried.
# Forecast/pick/ticket IDs and calibration fingerprints were always derived
# from the suffixed spellings, so hash inputs keep using them (``id_spelling``)
# and every existing ID stays identical. Persisted rows written before the
# rename are read back under the current names (``current_spelling``).
_ORIGINAL_SUFFIXES = (
    ("team_history_empirical", "_v1"),
    ("provider_prediction", "_v2"),
    ("history_provider_hybrid", "_v2"),
    ("adapter:espn-bpi", "-v1"),
    ("adapter:predixsport", "-v1"),
    ("global-basketball", "-v2"),
    ("recency", "_v1"),  # display tag only; never hashed
)
_TO_ORIGINAL = [
    (re.compile(rf"(?<![\w]){re.escape(name)}(?![\w])(?!{re.escape(suffix)})"), name + suffix)
    for name, suffix in _ORIGINAL_SUFFIXES[:-1]
]
_TO_CURRENT = [
    (re.compile(rf"(?<![\w]){re.escape(name + suffix)}(?![\w])"), name)
    for name, suffix in _ORIGINAL_SUFFIXES
]


def id_spelling(value: Optional[str]) -> Optional[str]:
    """Spelling used as a hash input (idempotent for already-original text)."""
    if isinstance(value, str):
        for pattern, original in _TO_ORIGINAL:
            value = pattern.sub(original, value)
    return value


def current_spelling(value: Any) -> Any:
    """Recursively map pre-rename names in persisted JSON to current names."""
    if isinstance(value, str):
        for pattern, current in _TO_CURRENT:
            value = pattern.sub(current, value)
        return value
    if isinstance(value, list):
        return [current_spelling(item) for item in value]
    if isinstance(value, dict):
        return {current_spelling(key): current_spelling(item) for key, item in value.items()}
    return value

# Reserved tag for calibration evidence produced before version stamping
# existed. Legacy rows are readable and explicit, and never merge with
# evidence carrying a known version fingerprint.
LEGACY_VERSION_TAG = "legacy"


#: Price provenances whose observed quote may price a paper-ticket leg.
#:
#: ``NAMED_BOOK`` is a bookmaker's own quote. ``AGGREGATE_CONSENSUS`` is the
#: host's representative/average quote across the books it lists: it is an
#: observed number with a published provenance, so operator decision
#: 2026-11-22 accepts it as a paper-ticket price. It is never relabelled a
#: named-book quote -- every card line that carries one says
#: ``AGGREGATE_CONSENSUS_PRICE``, and ``price_provenance_label`` carries the same
#: statement into ticket receipts.
#:
#: Still outside the paper lane: ``NO_PRICE`` (there is no number) and
#: ``EXCHANGE`` (a matched counterparty offer is nobody's bookmaker quote, and
#: nothing about an exchange fill is a published consensus either).
TICKET_PRICE_PROVENANCE = frozenset(
    {PriceProvenance.NAMED_BOOK, PriceProvenance.AGGREGATE_CONSENSUS}
)


@dataclass(frozen=True)
class BookEvidence:
    provider: str
    book: str
    observed_utc: str
    source_modified_utc: Optional[str]
    pre_match: bool
    main_line: bool
    frozen: bool
    prices: Dict[str, Optional[float]]
    # Live evidence is registry-stamped in the acquisition pipeline and
    # persisted legacy rows are decoded fail-closed by the operator. Defaults
    # retain compatibility for explicitly trusted fixture/manual construction.
    price_provenance: PriceProvenance = PriceProvenance.NAMED_BOOK
    source_permission: SourcePermission = SourcePermission.CLEARED
    operational_validation: OperationalValidation = OperationalValidation.VALIDATED
    game_id: Optional[str] = None
    market: Optional[str] = None
    period: Optional[str] = None
    line: Optional[float] = None

    def __post_init__(self) -> None:
        for field_name, enum_type in (
            ("price_provenance", PriceProvenance),
            ("source_permission", SourcePermission),
            ("operational_validation", OperationalValidation),
        ):
            value = getattr(self, field_name)
            if not isinstance(value, enum_type):
                object.__setattr__(self, field_name, enum_type(value))

    @classmethod
    def from_snapshot(cls, snapshot: BookSnapshot, *, frozen: bool) -> "BookEvidence":
        return cls(
            provider=snapshot.provider,
            book=snapshot.book,
            observed_utc=snapshot.observed_utc,
            source_modified_utc=snapshot.source_modified_utc,
            pre_match=snapshot.pre_match,
            main_line=snapshot.main_line,
            frozen=frozen,
            prices={
                "home": snapshot.home_price_decimal,
                "away": snapshot.away_price_decimal,
                "draw": snapshot.draw_price_decimal,
                "over": snapshot.over_price_decimal,
                "under": snapshot.under_price_decimal,
            },
            price_provenance=snapshot.price_provenance,
            source_permission=snapshot.source_permission,
            operational_validation=snapshot.operational_validation,
            game_id=snapshot.game_id,
            market=snapshot.market.value,
            period=snapshot.period.value,
            line=snapshot.line,
        )

    @property
    def key(self) -> str:
        return f"{self.provider}|{self.book}"

    def price_for(self, selection: str) -> Optional[float]:
        price = self.prices.get(selection)
        if price is None or not math.isfinite(price) or price <= 1.0:
            return None
        return float(price)

    @property
    def ticket_price_eligible(self) -> bool:
        """Whether a quote may price a paper-ticket leg.

        A named-book quote qualifies, and so does an aggregate consensus quote:
        both are observed numbers carrying a published provenance, and operator
        decision 2026-11-22 accepts the consensus average so that aggregate-only
        lanes are not silently limited to zero tickets for ever. The provenance
        is never laundered -- :attr:`price_provenance_label` and every card line
        keep saying which of the two this is.

        Unresolved permission and operational-validation labels remain durable,
        visible audit metadata, but they do not suppress a paper ticket from an
        otherwise exact, current quote. An explicitly prohibited source, a
        price-less record, and a bare exchange match remain outside the lane.
        """

        return (
            self.price_provenance in TICKET_PRICE_PROVENANCE
            and self.source_permission is not SourcePermission.PROHIBITED
        )

    @property
    def price_provenance_label(self) -> str:
        """Short label for a receipt, card line, or audit row.

        Deliberately asymmetric: an aggregate average never gets the phrase
        "named book".
        """

        if self.price_provenance is PriceProvenance.AGGREGATE_CONSENSUS:
            return "AGGREGATE CONSENSUS AVERAGE — NOT A NAMED-BOOK QUOTE"
        if self.price_provenance is PriceProvenance.EXCHANGE:
            return "EXCHANGE MATCH — NOT A NAMED-BOOK QUOTE"
        if self.price_provenance is PriceProvenance.NO_PRICE:
            return "NO PRICE OBSERVED"
        return "NAMED-BOOK QUOTE"


def opposite_selection(
    market: str | Market,
    period: str | Period,
    selection: str,
    *,
    has_draw: bool = False,
) -> Optional[str]:
    """Return a unique opposing selection, without deriving any price.

    First-half moneylines are three-way in this basketball model, even when a
    partial book snapshot has no draw quote. Full-game moneylines are two-way
    unless a draw quote explicitly identifies a three-way market.
    """
    market_value = market.value if isinstance(market, Market) else str(market)
    period_value = period.value if isinstance(period, Period) else str(period)
    if period_value not in {item.value for item in Period}:
        return None
    if market_value == Market.MONEYLINE.value:
        if period_value != Period.FULL_GAME.value or has_draw:
            return None
        return {"home": "away", "away": "home"}.get(selection)
    if market_value == Market.SPREAD.value:
        return {"home": "away", "away": "home"}.get(selection)
    if market_value == Market.TOTAL.value:
        return {"over": "under", "under": "over"}.get(selection)
    return None


@dataclass
class Forecast:
    game_id: str
    league: str
    scheduled_utc: str
    home_name: str
    away_name: str
    market: str
    period: str
    selection: str
    raw_probability: float
    alternative_probabilities: Dict[str, float]
    source: str
    line: Optional[float] = None  # total threshold / home-oriented spread handicap
    push_probability: float = 0.0
    expected_margin: Optional[float] = None
    expected_total: Optional[float] = None
    training_games: int = 0
    residual_games: int = 0
    team_history: Optional[Dict[str, Any]] = None
    book: Optional[BookEvidence] = None
    prediction_provider: Optional[str] = None
    prediction_observed_utc: Optional[str] = None
    prediction_frozen: bool = False
    prediction_model: Optional[str] = None
    prediction_model_version: Optional[str] = None
    prediction_produced_by: Optional[str] = None
    role: Optional[str] = None
    outcome: Optional[str] = None
    calibrated_probability: Optional[float] = None
    calibration: Dict[str, Any] = field(default_factory=dict)
    eligibility: Dict[str, Any] = field(default_factory=dict)
    calibration_version: Optional[str] = None
    shadow_calibration: Dict[str, Any] = field(default_factory=dict)
    # Availability-adjustment metadata; populated only on the separate
    # context_availability surface, always None on base and provider surfaces.
    context: Optional[Dict[str, Any]] = None
    # Observational venue/rest evidence captured at pick time (tri-state
    # neutral_site + per-side rest hours/back-to-back). Evidence only; never
    # hashed into forecast_id and never alters gates or probabilities.
    venue_rest_evidence: Optional[Dict[str, Any]] = None
    # Earliest two-sided quote seen for this book/market/period ({observed_utc,
    # line, prices}); the open side of the line. Evidence only; never prices.
    early_book: Optional[Dict[str, Any]] = None

    def __post_init__(self) -> None:
        if self.calibration_version is not None and (
            not isinstance(self.calibration_version, str)
            or not self.calibration_version
            or self.calibration_version == LEGACY_VERSION_TAG
        ):
            raise ValueError("calibration_version must be a non-empty, non-legacy string")
        for name, value in (
            ("raw_probability", self.raw_probability),
            ("push_probability", self.push_probability),
        ):
            if not math.isfinite(value) or not 0.0 <= value <= 1.0:
                raise ValueError(f"{name} must be a finite probability")
        if self.book is not None and not self.book.pre_match:
            raise ValueError("a forecast cannot use a post-tip book observation")

    @property
    def segment_key(self) -> tuple[str, str, str, str]:
        return (self.league, self.market, self.period, self.source)

    @property
    def version_tag(self) -> str:
        """Explicit calibration-evidence version tag.

        Records without version information carry the reserved ``legacy`` tag;
        they stay readable and are never silently merged with known versions.
        """
        return self.calibration_version or LEGACY_VERSION_TAG

    @property
    def versioned_segment_key(self) -> tuple[str, str, str, str, str]:
        return (*self.segment_key, self.version_tag)

    @property
    def market_key(self) -> tuple[str, str, str]:
        return (self.game_id, self.market, self.period)

    @property
    def forecast_id(self) -> str:
        identity = [
            self.game_id,
            self.market,
            self.period,
            self.selection,
            "" if self.line is None else f"{self.line:g}",
            id_spelling(self.source),
            self.prediction_observed_utc or "",
            self.book.key if self.book else "no_book",
            self.book.observed_utc if self.book else "",
            id_spelling(MODEL_VERSION),
        ]
        # Preserve legacy IDs, but distinguish forecasts whose calibration
        # segment is explicitly stamped with a model/config fingerprint.
        if self.calibration_version is not None:
            identity.append(id_spelling(self.calibration_version))
        return hashlib.sha256("|".join(identity).encode()).hexdigest()[:20]

    @property
    def decimal_price(self) -> Optional[float]:
        return self.book.price_for(self.selection) if self.book else None

    @property
    def opposite_selection(self) -> Optional[str]:
        return opposite_selection(
            self.market,
            self.period,
            self.selection,
            has_draw=bool(self.book and self.book.prices.get("draw") is not None),
        )

    @property
    def opposite_decimal_price(self) -> Optional[float]:
        side = self.opposite_selection
        if (
            self.book is None
            or side is None
            or self.book.game_id != self.game_id
            or self.book.market != self.market
            or self.book.period != self.period
            or self.book.line != self.line
        ):
            return None
        return self.book.price_for(side)

    @property
    def decision_explanation(self) -> Dict[str, Any]:
        """Structured, data-backed explanation of this forecast's decision state.

        Every field mirrors an existing calculation; nothing is inferred and no
        labels are invented. ``effective_sample_size`` appears only when a
        shadow evaluation populated ``shadow_calibration``. Consuming the
        remaining keys of ``to_dict`` is unaffected: this block is additive.
        """
        explanation: Dict[str, Any] = {
            "segment": {
                "league": self.league,
                "market": self.market,
                "period": self.period,
                "source": self.source,
                "calibration_version": self.version_tag,
            },
            "calibration": dict(self.calibration) if self.calibration else None,
            "eligibility": (
                {
                    "acca_eligible": self.eligibility.get("acca_eligible"),
                    "reasons": list(self.eligibility.get("reasons", [])),
                    "evidence_state": self.eligibility.get("evidence_state"),
                }
                if self.eligibility
                else None
            ),
            "provenance": {
                "prediction": (
                    {
                        "provider": self.prediction_provider,
                        "model": self.prediction_model,
                        "model_version": self.prediction_model_version,
                        "produced_by": self.prediction_produced_by,
                        "observed_utc": self.prediction_observed_utc,
                        "frozen": self.prediction_frozen,
                    }
                    if self.prediction_provider
                    else None
                ),
                "book": (
                    {
                        "book": self.book.book,
                        "provider": self.book.provider,
                        "observed_utc": self.book.observed_utc,
                        "pre_match": self.book.pre_match,
                        "frozen": self.book.frozen,
                        "main_line": self.book.main_line,
                    }
                    if self.book
                    else None
                ),
            },
            "prices": {
                "selected_decimal_price": self.decimal_price,
                "opposite_selection": self.opposite_selection,
                "opposite_decimal_price": self.opposite_decimal_price,
            },
        }
        if self.shadow_calibration:
            explanation["effective_sample_size"] = self.shadow_calibration.get("ess")
            explanation["shadow_calibration"] = {
                **self.shadow_calibration,
                # Preserve the human-facing name while retaining the original
                # ``probability`` key for lossless operator rehydration.
                "candidate_probability": self.shadow_calibration.get("probability"),
            }
        return explanation

    def to_dict(self) -> Dict[str, Any]:
        book = None
        if self.book is not None:
            book = {
                "provider": self.book.provider,
                "book": self.book.book,
                "observed_utc": self.book.observed_utc,
                "source_modified_utc": self.book.source_modified_utc,
                "pre_match": self.book.pre_match,
                "main_line": self.book.main_line,
                "frozen": self.book.frozen,
                "price_provenance": self.book.price_provenance.value,
                "source_permission": self.book.source_permission.value,
                "operational_validation": self.book.operational_validation.value,
                "ticket_price_eligible": self.book.ticket_price_eligible,
                "price_provenance_label": self.book.price_provenance_label,
                "game_id": self.book.game_id,
                "market": self.book.market,
                "period": self.book.period,
                "line": self.book.line,
                "selected_decimal_price": self.decimal_price,
                "side_prices": dict(self.book.prices),
            }
            if self.early_book:
                book["early_observed_utc"] = self.early_book.get("observed_utc")
                book["early_line"] = self.early_book.get("line")
                book["early_side_prices"] = dict(self.early_book.get("prices") or {})
        return {
            "forecast_id": self.forecast_id,
            "game_id": self.game_id,
            "league": self.league,
            "scheduled_utc": self.scheduled_utc,
            "home": self.home_name,
            "away": self.away_name,
            "market": self.market,
            "period": self.period,
            "selection": self.selection,
            "line": self.line,
            "role": self.role,
            "raw_probability": round(self.raw_probability, 6),
            "calibrated_probability": (
                round(self.calibrated_probability, 6)
                if self.calibrated_probability is not None
                else None
            ),
            "push_probability": round(self.push_probability, 6),
            "alternative_probabilities": {
                key: round(value, 6)
                for key, value in sorted(self.alternative_probabilities.items())
            },
            "expected_margin": self.expected_margin,
            "expected_total": self.expected_total,
            "context": self.context,
            "venue_rest_evidence": (
                dict(self.venue_rest_evidence)
                if self.venue_rest_evidence is not None
                else None
            ),
            "model": self.source,
            "model_version": MODEL_VERSION,
            "calibration_version": self.calibration_version,
            "training_games": self.training_games,
            "residual_games": self.residual_games,
            "team_history": (dict(self.team_history) if self.team_history is not None else None),
            "prediction": (
                {
                    "provider": self.prediction_provider,
                    "model": self.prediction_model,
                    "model_version": self.prediction_model_version,
                    "produced_by": self.prediction_produced_by,
                    "observed_utc": self.prediction_observed_utc,
                    "frozen": self.prediction_frozen,
                }
                if self.prediction_provider
                else None
            ),
            "book": book,
            "outcome": self.outcome,
            "calibration": self.calibration,
            "eligibility": self.eligibility,
            "explanation": self.decision_explanation,
        }


def _period_scores(game: Game, period: Period) -> Optional[tuple[float, float]]:
    if game.actual is None:
        return None
    actual = game.actual
    if period is Period.FULL_GAME:
        if actual.home_final is None or actual.away_final is None:
            return None
        return float(actual.home_final), float(actual.away_final)

    home: list[Optional[float]]
    away: list[Optional[float]]
    if period in {Period.H1, Period.H2}:
        if actual.period_kind is PeriodKind.HALVES:
            if len(actual.home_quarters) != 2 or len(actual.away_quarters) != 2:
                return None
            index = 0 if period is Period.H1 else 1
            home = [actual.home_quarters[index]]
            away = [actual.away_quarters[index]]
        elif actual.period_kind is PeriodKind.QUARTERS:
            if len(actual.home_quarters) != 4 or len(actual.away_quarters) != 4:
                return None
            bounds = (0, 2) if period is Period.H1 else (2, 4)
            home = actual.home_quarters[slice(*bounds)]
            away = actual.away_quarters[slice(*bounds)]
        else:
            return None
    elif period in {Period.Q1, Period.Q2, Period.Q3, Period.Q4}:
        if (
            actual.period_kind is not PeriodKind.QUARTERS
            or len(actual.home_quarters) != 4
            or len(actual.away_quarters) != 4
        ):
            return None
        index = int(period.value[1]) - 1
        home = [actual.home_quarters[index]]
        away = [actual.away_quarters[index]]
    else:
        return None
    if any(value is None for value in [*home, *away]):
        return None
    return float(sum(home)), float(sum(away))


def grade_forecast(forecast: Forecast, game: Game) -> Optional[str]:
    """Grade a frozen forecast against an already reconciled official final."""
    if game.actual is None or not game.actual.reconciles()[0]:
        return None
    market = Market(forecast.market)
    period = Period(forecast.period)
    scores = _period_scores(game, period)
    if market is Market.HIGHEST_QUARTER:
        quarters = []
        for quarter in (Period.Q1, Period.Q2, Period.Q3, Period.Q4):
            score = _period_scores(game, quarter)
            if score is None:
                return None
            quarters.append(sum(score))
        highest = max(quarters)
        index = int(forecast.selection[1]) - 1
        # This is explicitly a highest-or-tied research forecast. Book rules
        # can settle dead heats differently, so unpriced HQ is not acca eligible.
        return "win" if quarters[index] == highest else "loss"
    if scores is None:
        return None
    home, away = scores
    if market is Market.MONEYLINE:
        actual = "home" if home > away else "away" if away > home else "draw"
        return "win" if forecast.selection == actual else "loss"
    if forecast.line is None:
        return None
    if market is Market.TOTAL:
        difference = home + away - forecast.line
        desired = 1 if forecast.selection == "over" else -1
    elif market is Market.SPREAD:
        home_cover = home + forecast.line - away
        difference = home_cover if forecast.selection == "home" else -home_cover
        desired = 1
    else:
        return None
    if abs(difference) <= 1e-9:
        return "push"
    return "win" if difference * desired > 0 else "loss"


__all__ = [
    "BookEvidence",
    "Forecast",
    "LEGACY_VERSION_TAG",
    "MODEL_VERSION",
    "TICKET_PRICE_PROVENANCE",
    "current_spelling",
    "grade_forecast",
    "id_spelling",
    "opposite_selection",
]
