"""Regression tests for evidence-scaled spread anchoring, directional Platt
calibration, paired Model-vs-Book Brier statistical margin, and ROI-band gates."""

from __future__ import annotations

from datetime import datetime, timedelta, timezone
import random

import pytest

from forecasting.accas import filter_paper_candidate_picks
from forecasting.harness import (
    CalibrationConfig,
    IncrementalProfileBuilder,
    apply_profiles,
    build_profiles,
)
from forecasting.model import ANCHOR_MAX_TILT_SIGMA, ForecastConfig, HistoryModel
from forecasting.types import BookEvidence, Forecast
from ingestion.models import (
    ActualResult,
    BookSnapshot,
    Game,
    GameStatus,
    League,
    Market,
    Period,
    PeriodKind,
    PriceProvenance,
)

UTC = timezone.utc


def _iso(dt: datetime) -> str:
    return dt.isoformat().replace("+00:00", "Z")


def _make_game(
    game_id: str,
    tip: datetime,
    home: str,
    away: str,
    home_pts: int | None = None,
    away_pts: int | None = None,
) -> Game:
    final = home_pts is not None and away_pts is not None
    actual = (
        ActualResult(
            period_kind=PeriodKind.HALVES,
            home_quarters=[home_pts // 2, home_pts - home_pts // 2],
            away_quarters=[away_pts // 2, away_pts - away_pts // 2],
            home_final=home_pts,
            away_final=away_pts,
            source="official-test",
        )
        if final
        else None
    )
    return Game(
        game_id=game_id,
        league=League.NCAA_M,
        season="2026-27",
        scheduled_utc=_iso(tip),
        home_team_id=home.lower().replace(" ", "_"),
        away_team_id=away.lower().replace(" ", "_"),
        home_name=home,
        away_name=away,
        status=GameStatus.FINAL if final else GameStatus.SCHEDULED,
        actual=actual,
    )


def _spread_forecast(
    game_id: str,
    scheduled_utc: str,
    *,
    selection: str = "away",
    raw_probability: float = 0.60,
    calibrated_probability: float | None = None,
    outcome: str | None = None,
    calibration_version: str = "team_history_empirical-100fce47fc9f",
    selected_price: float = 1.91,
    opposite_price: float = 1.91,
    observed_utc: str | None = None,
    main_line: bool = True,
    sufficient: bool = True,
) -> Forecast:
    obs = observed_utc or (
        _iso(datetime.fromisoformat(scheduled_utc.replace("Z", "+00:00")) - timedelta(hours=1))
    )
    book = BookEvidence(
        provider="draftkings",
        book="DraftKings",
        observed_utc=obs,
        source_modified_utc=None,
        pre_match=True,
        main_line=main_line,
        frozen=True,
        prices={
            "home": opposite_price if selection == "away" else selected_price,
            "away": selected_price if selection == "away" else opposite_price,
        },
        price_provenance=PriceProvenance.NAMED_BOOK,
        game_id=game_id,
        market="spread",
        period="full_game",
        line=-12.5,
    )
    return Forecast(
        game_id=game_id,
        league="NCAA_M",
        scheduled_utc=scheduled_utc,
        home_name="Strong Home",
        away_name="Thin Visitor",
        market="spread",
        period="full_game",
        selection=selection,
        raw_probability=raw_probability,
        alternative_probabilities={
            "home": raw_probability if selection == "home" else 1.0 - raw_probability,
            "away": raw_probability if selection == "away" else 1.0 - raw_probability,
        },
        source="team_history_empirical",
        line=-12.5,
        calibration_version=calibration_version,
        calibrated_probability=calibrated_probability,
        outcome=outcome,
        book=book,
        team_history={"sufficient_for_accas": True},
        calibration={
            "status": "calibrated" if sufficient else "provisional",
            "n": 60 if sufficient else 5,
            "brier_score": 0.24,
            "sufficient_for_accas": sufficient,
            "calibration_version": calibration_version,
        },
        eligibility={"acca_eligible": True, "reasons": [], "advisories": []},
    )


def test_evidence_scaled_anchor_eliminates_early_season_underdog_fade():
    """Thin-history teams facing large spreads must not trigger fake underdog fades,
    and mature-sample divergence must remain clamped within ANCHOR_MAX_TILT_SIGMA."""
    base = datetime(2026, 11, 1, 18, 0, tzinfo=UTC)
    rng = random.Random(7)
    history: list[Game] = []
    # Build 60 league games across 30 filler teams so residuals are populated,
    # while "Elite Home" has 6 wins and "Thin Away" has only 1 game (thin sample).
    filler = [f"Team{i}" for i in range(30)]
    for i in range(60):
        h = filler[i % len(filler)]
        a = filler[(i * 7 + 3) % len(filler)]
        if h == a:
            a = filler[(i + 1) % len(filler)]
        margin = rng.randint(-18, 18)
        h_pts = 75 + margin // 2
        a_pts = 75 - margin // 2
        history.append(_make_game(f"bg-{i}", base + timedelta(hours=4 * i), h, a, h_pts, a_pts))
    for i in range(6):
        history.append(
            _make_game(
                f"eh-{i}",
                base + timedelta(days=12, hours=12 * i),
                "Elite Home",
                filler[i],
                82,
                74,
            )
        )
    history.append(
        _make_game("ta-0", base + timedelta(days=15), "Thin Away", filler[0], 73, 75)
    )

    tip = base + timedelta(days=20)
    target = _make_game("target-buy-game", tip, "Elite Home", "Thin Away")
    obs = _iso(tip - timedelta(hours=1))
    snapshots = [
        BookSnapshot(
            game_id=target.game_id,
            provider="draftkings",
            book="DraftKings",
            observed_utc=obs,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=-20.5,
            home_price_decimal=1.91,
            away_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        BookSnapshot(
            game_id=target.game_id,
            provider="draftkings",
            book="DraftKings",
            observed_utc=obs,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=-16.5,
            home_price_decimal=1.55,
            away_price_decimal=2.55,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=False,
        ),
    ]

    unscaled_model = HistoryModel(
        ForecastConfig(
            recalibrate_expectations=True,
            posted_line_model_weight=0.2,
            anchor_dispersion_rescale=True,
            venue_split_ratings=True,
            anchor_evidence_scaled=False,
        )
    )
    scaled_model = HistoryModel(
        ForecastConfig(
            recalibrate_expectations=True,
            posted_line_model_weight=0.2,
            anchor_dispersion_rescale=True,
            venue_split_ratings=True,
            anchor_evidence_scaled=True,
        )
    )

    unscaled = unscaled_model.lines(target, history, snapshots, {"draftkings": True})
    scaled = scaled_model.lines(target, history, snapshots, {"draftkings": True})
    unscaled_main = next(row for row in unscaled if row.book and row.book.main_line)
    scaled_main = next(row for row in scaled if row.book and row.book.main_line)
    scaled_alt = next(row for row in scaled if row.book and not row.book.main_line)

    # Unscaled fixed 0.20 blend fabricates a strong underdog fade on -20.5.
    assert unscaled_main.selection == "away"
    assert unscaled_main.raw_probability > 0.54
    # Evidence-scaled anchor throttles thin-opponent weight dramatically.
    assert scaled_main.alternative_probabilities["away"] < unscaled_main.alternative_probabilities["away"]
    assert abs(scaled_main.alternative_probabilities["away"] - 0.50) < 0.04
    # Monotonicity across alternate lines is preserved (Home -16.5 > Home -20.5).
    assert scaled_alt.alternative_probabilities["home"] > scaled_main.alternative_probabilities["home"]

    # Tilt clamp check: even with mature teams (min_eff >= team_prior_games) and
    # extreme 40-point model-vs-market disagreement, mean shift <= ANCHOR_MAX_TILT_SIGMA * sigma.
    dist = scaled_model.distribution(target, history, Period.FULL_GAME)
    assert dist is not None
    mature_baseline = type(dist.baseline)(
        home=100.0,
        away=60.0,
        games=dist.baseline.games,
        home_team_effective_games=20.0,
        away_team_effective_games=20.0,
    )
    shifted = scaled_model._anchored_distribution(
        dist.margins,
        mature_baseline,
        40.0,
        -10.0,
        League.NCAA_M,
        Market.SPREAD,
        Period.FULL_GAME,
        base_weight=0.5,
    )
    residuals = [v - 40.0 for v in dist.margins]
    mean_res = sum(residuals) / len(residuals)
    raw_sigma = (sum((r - mean_res) ** 2 for r in residuals) / len(residuals)) ** 0.5
    scale = scaled_model._anchored_dispersion_scale(
        dist.margins,
        40.0,
        scaled_model._anchor_market_sigma_prior(League.NCAA_M, Market.SPREAD, Period.FULL_GAME),
        0.5,
    )
    expected_max_mean = -10.0 + ANCHOR_MAX_TILT_SIGMA * scale * raw_sigma
    # Mean-centered symmetrization places the distribution mean directly at anchored_mean.
    actual_anchored_mean = sum(shifted) / len(shifted)
    assert actual_anchored_mean == pytest.approx(expected_max_mean, abs=1e-6)


def test_platt_compresses_overconfident_spread_fades_and_matches_incremental_builder():
    """Directional Platt collapses slope on zero-skill overconfident spread fades
    (turning fake +EV negative) and matches IncrementalProfileBuilder bit-for-bit."""
    base = datetime(2026, 11, 12, 12, 0, tzinfo=UTC)
    cfg = CalibrationConfig(calibration_epoch_utc="2026-11-10T00:00:00Z", min_samples=30)
    tracker = IncrementalProfileBuilder(cfg)
    history: list[Forecast] = []

    # Exact 50% realized win rate across raw probabilities 0.54..0.72 (zero skill,
    # pure overconfidence — higher confidence does NOT win more often).
    for i in range(200):
        raw_p = 0.54 + (i % 10) * 0.02
        side = "away" if (i // 2) % 2 == 0 else "home"
        outcome = "win" if i % 2 == 0 else "loss"
        row = _spread_forecast(
            f"g-{i}",
            _iso(base + timedelta(hours=i)),
            selection=side,
            raw_probability=raw_p,
            outcome=outcome,
        )
        history.append(row)
        tracker.add(row)

    profiles = build_profiles(history, cfg)
    incremental_profiles = tracker.profiles()
    assert set(profiles.keys()) == set(incremental_profiles.keys())
    for key, exp in profiles.items():
        assert incremental_profiles[key] == exp
        assert incremental_profiles[key].to_dict() == exp.to_dict()

    (profile,) = profiles.values()
    assert profile.use_platt is True
    assert profile.platt_slope < 0.35

    probe_platt = _spread_forecast("live-1", _iso(base + timedelta(days=10)), selection="away", raw_probability=0.70)
    probe_add = _spread_forecast("live-1", _iso(base + timedelta(days=10)), selection="away", raw_probability=0.70)
    apply_profiles([probe_platt], profiles, cfg)
    add_cfg = CalibrationConfig(
        calibration_epoch_utc="2026-11-10T00:00:00Z", min_samples=30, use_platt=False
    )
    apply_profiles([probe_add], build_profiles(history, add_cfg), add_cfg)

    # Additive shift subtracts a flat mean bias (~ -0.115), leaving 0.70 -> ~0.585 (+11.7% fake EV @ 1.91).
    assert probe_add.calibrated_probability * 1.91 > 1.0
    # Platt collapses the overconfident fade below break-even (EV < 0 -> no bet).
    assert probe_platt.calibrated_probability * 1.91 < 1.0
    assert probe_platt.calibration["calibration_method"] == "platt_directional"


def test_platt_mirrored_two_way_preserves_complementarity_and_directional_bias():
    """Mirrored 2-way rows preserve p_home + p_away == 1.0, asymmetric selected-side
    rows separate home/away bias, and single-side rows avoid collinearity."""
    base = datetime(2026, 11, 12, 12, 0, tzinfo=UTC)
    cfg = CalibrationConfig(
        calibration_epoch_utc="2026-11-10T00:00:00Z", min_samples=20, platt_min_samples=20
    )

    # 1) Mirrored 2-way rows with systematic away/underdog penalty.
    mirrored_rows: list[Forecast] = []
    for i in range(40):
        ts = _iso(base + timedelta(hours=i))
        raw_h = 0.55 if i % 2 == 0 else 0.45
        home_won = (i % 5) != 0  # 80% home win rate
        mirrored_rows.append(
            _spread_forecast(
                f"m-{i}", ts, selection="home", raw_probability=raw_h, outcome="win" if home_won else "loss"
            )
        )
        mirrored_rows.append(
            _spread_forecast(
                f"m-{i}",
                ts,
                selection="away",
                raw_probability=1.0 - raw_h,
                outcome="loss" if home_won else "win",
            )
        )
    (mirrored_profile,) = build_profiles(mirrored_rows, cfg).values()
    assert mirrored_profile.platt_mirrored is True
    assert mirrored_profile.platt_intercept == 0.0
    assert mirrored_profile.platt_directional_intercept > 0.0
    p_home = mirrored_profile.calibrate(0.60, cfg, selection="home")
    p_away = mirrored_profile.calibrate(0.40, cfg, selection="away")
    assert p_home + p_away == pytest.approx(1.0, abs=1e-12)

    # 2) Selected-side-only asymmetric bias: home wins 75%, away wins 35% at raw=0.60.
    asym_rows: list[Forecast] = []
    for i in range(80):
        ts = _iso(base + timedelta(hours=i))
        side = "home" if i % 2 == 0 else "away"
        idx = i // 2
        won = (idx % 4 != 0) if side == "home" else (idx % 3 == 0)
        asym_rows.append(
            _spread_forecast(
                f"a-{i}", ts, selection=side, raw_probability=0.60, outcome="win" if won else "loss"
            )
        )
    (asym_profile,) = build_profiles(asym_rows, cfg).values()
    assert asym_profile.platt_mirrored is False
    assert asym_profile.platt_directional is True
    assert asym_profile.calibrate(0.60, cfg, selection="home") > asym_profile.calibrate(
        0.60, cfg, selection="away"
    )

    # 3) Single-side-only segment (only "home" observed): directional term disabled.
    single_side_rows = [
        _spread_forecast(
            f"s-{i}",
            _iso(base + timedelta(hours=i)),
            selection="home",
            raw_probability=0.65,
            outcome="win" if i % 2 == 0 else "loss",
        )
        for i in range(30)
    ]
    (single_profile,) = build_profiles(single_side_rows, cfg).values()
    assert single_profile.platt_directional is False
    assert single_profile.platt_directional_intercept == 0.0
    assert single_profile.calibrate(0.65, cfg, selection="home") == pytest.approx(
        single_profile.calibrate(0.65, cfg, selection="away")
    )


def test_paired_history_prevents_day_one_version_bypass_and_enforces_no_leakage():
    """New calibration_version candidates must be evaluated immediately against
    prequential paired_history rather than bypassing the Brier gate with n=0."""
    as_of = datetime(2026, 11, 30, 12, 0, tzinfo=UTC)
    old_ver = "team_history_empirical-old000000000"
    new_ver = "team_history_empirical-100fce47fc9f"

    # settled_pick_audit has positive ROI under the RETIRED version only.
    retired_audit = [
        _spread_forecast(
            f"old-{i}",
            _iso(as_of - timedelta(days=10, hours=i)),
            raw_probability=0.58,
            calibrated_probability=0.58,
            outcome="win" if i % 5 != 0 else "loss",
            calibration_version=old_ver,
        )
        for i in range(25)
    ]
    # Walk-forward prequential records under NEW version lose to the book (0.62 vs 50% book, 45% wins).
    prequential_new = [
        _spread_forecast(
            f"preq-{i}",
            _iso(as_of - timedelta(days=6, hours=i)),
            raw_probability=0.62,
            calibrated_probability=0.62,
            outcome="win" if i < 18 else "loss",  # 18/40 = 45%
            calibration_version=new_ver,
        )
        for i in range(40)
    ]
    # Add 20 future/within-delay records that must be strictly ignored (no leakage).
    future_new = [
        _spread_forecast(
            f"fut-{i}",
            _iso(as_of - timedelta(hours=2)),  # inside 4h availability delay
            raw_probability=0.95,
            calibrated_probability=0.95,
            outcome="win",
            calibration_version=new_ver,
        )
        for i in range(20)
    ]
    candidate = _spread_forecast(
        "live-spread",
        _iso(as_of + timedelta(hours=5)),
        raw_probability=0.58,
        calibrated_probability=0.58,
        outcome=None,
        calibration_version=new_ver,
        observed_utc=_iso(as_of - timedelta(minutes=30)),
    )

    # Without paired_history, version-keyed gate sees n=0 for new_ver and bypasses!
    admitted_blind, summary_blind = filter_paper_candidate_picks(
        [candidate],
        retired_audit,
        as_of_utc=_iso(as_of),
        minimum_historical_picks_for_band=20,
        minimum_adjusted_roi=0.02,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
        require_named_book_quote=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=30,
        min_book_brier_edge=0.002,
        require_book_brier_se_margin=True,
    )
    assert len(admitted_blind) == 1
    assert summary_blind["excluded_worse_than_book_brier_count"] == 0

    # With paired_history=prequential_new + future_new, gate sees exactly n=40 (future ignored) and blocks!
    admitted_vetted, summary_vetted = filter_paper_candidate_picks(
        [candidate],
        retired_audit,
        paired_history=prequential_new + future_new,
        as_of_utc=_iso(as_of),
        minimum_historical_picks_for_band=20,
        minimum_adjusted_roi=0.02,
        require_positive_expected_value=True,
        require_point_in_time_price=True,
        require_named_book_quote=True,
        require_model_beats_book_brier=True,
        min_book_brier_samples=30,
        min_book_brier_edge=0.002,
        require_book_brier_se_margin=True,
    )
    assert admitted_vetted == []
    assert summary_vetted["excluded_worse_than_book_brier_count"] == 1
    seg_key = f"NCAA_M:spread:full_game:team_history_empirical:{new_ver}"
    assert summary_vetted["segment_book_brier"][seg_key]["n"] == 40
    assert summary_vetted["segment_book_brier"][seg_key]["beats_book"] is False


def test_paired_brier_statistical_margin_blocks_coin_flip_noise_and_admits_real_edge():
    """Model must beat book Brier by >= max(min_book_brier_edge, paired_se)."""
    as_of = datetime(2026, 11, 30, 12, 0, tzinfo=UTC)
    ver = "team_history_empirical-100fce47fc9f"

    def _run(history: list[Forecast], candidate: Forecast):
        return filter_paper_candidate_picks(
            [candidate],
            history,
            as_of_utc=_iso(as_of),
            minimum_historical_picks_for_band=1,
            require_positive_expected_value=True,
            require_point_in_time_price=True,
            require_named_book_quote=True,
            require_model_beats_book_brier=True,
            min_book_brier_samples=30,
            min_book_brier_edge=0.002,
            require_book_brier_se_margin=True,
        )

    candidate = _spread_forecast(
        "cand",
        _iso(as_of + timedelta(hours=3)),
        raw_probability=0.58,
        calibrated_probability=0.58,
        calibration_version=ver,
        observed_utc=_iso(as_of - timedelta(minutes=20)),
    )
    seg_key = f"NCAA_M:spread:full_game:team_history_empirical:{ver}"

    # Case A: tiny noisy edge (book=0.50, model=0.55 on wins and 0.54 on losses -> tiny -0.0005 delta << SE).
    noisy_history: list[Forecast] = []
    for i in range(40):
        won = i < 21  # 52.5% win rate
        noisy_history.append(
            _spread_forecast(
                f"n-{i}",
                _iso(as_of - timedelta(days=5, hours=i)),
                raw_probability=0.55 if won else 0.54,
                calibrated_probability=0.55 if won else 0.54,
                outcome="win" if won else "loss",
                calibration_version=ver,
            )
        )
    admitted_noisy, summary_noisy = _run(noisy_history, candidate)
    stats_noisy = summary_noisy["segment_book_brier"][seg_key]
    assert stats_noisy["model_brier"] < stats_noisy["book_brier"]
    assert stats_noisy["brier_delta_se"] > 0.0
    assert stats_noisy["beats_book"] is False
    assert admitted_noisy == []

    # Case B: decisive true skill edge (model=0.59 on wins, 0.52 on losses vs 0.50 book, 70% win rate -> delta ~ -0.025 >> SE).
    sharp_history: list[Forecast] = []
    for i in range(40):
        won = i < 28  # 70% win rate
        cal_p = 0.59 if won else 0.52
        sharp_history.append(
            _spread_forecast(
                f"sh-{i}",
                _iso(as_of - timedelta(days=5, hours=i)),
                raw_probability=cal_p,
                calibrated_probability=cal_p,
                outcome="win" if won else "loss",
                calibration_version=ver,
            )
        )
    admitted_sharp, summary_sharp = _run(sharp_history, candidate)
    stats_sharp = summary_sharp["segment_book_brier"][seg_key]
    assert stats_sharp["beats_book"] is True
    assert stats_sharp["brier_delta"] <= -stats_sharp["required_brier_edge"]
    assert len(admitted_sharp) == 1


def test_hardened_roi_band_requires_20_picks_and_two_percent_adjusted_roi():
    """Bands with <20 picks or shrunk adjusted ROI < +2% must not qualify."""
    as_of = datetime(2026, 11, 30, 12, 0, tzinfo=UTC)
    candidate = _spread_forecast(
        "live",
        _iso(as_of + timedelta(hours=3)),
        raw_probability=0.56,
        calibrated_probability=0.56,
        observed_utc=_iso(as_of - timedelta(minutes=20)),
    )

    def _history(wins: int, losses: int) -> list[Forecast]:
        rows: list[Forecast] = []
        total = wins + losses
        ts = _iso(as_of - timedelta(days=4))
        for i in range(total):
            rows.append(
                _spread_forecast(
                    f"h-{i}",
                    ts,
                    raw_probability=0.56,
                    calibrated_probability=0.56,
                    outcome="win" if i < wins else "loss",
                    selected_price=1.91,
                    opposite_price=1.91,
                )
            )
        return rows

    # 15 wins / 0 losses -> huge ROI, but n=15 < 20 -> rejected.
    admitted_small, _ = filter_paper_candidate_picks(
        [candidate],
        _history(15, 0),
        as_of_utc=_iso(as_of),
        minimum_historical_picks_for_band=20,
        minimum_adjusted_roi=0.02,
        require_positive_expected_value=True,
    )
    assert admitted_small == []

    # 16 wins / 14 losses @ 1.91 -> +1.86% raw ROI (< 2% adjusted) -> rejected.
    admitted_thin, summary_thin = filter_paper_candidate_picks(
        [candidate],
        _history(16, 14),
        as_of_utc=_iso(as_of),
        minimum_historical_picks_for_band=20,
        minimum_adjusted_roi=0.02,
        require_positive_expected_value=True,
    )
    assert admitted_thin == []
    assert 0.0 < summary_thin["bands"][0]["adjusted_roi"] < 0.02

    # 18 wins / 12 losses @ 1.91 -> +14.6% ROI (>= 2% adjusted, n=30 >= 20) -> admitted.
    admitted_strong, summary_strong = filter_paper_candidate_picks(
        [candidate],
        _history(18, 12),
        as_of_utc=_iso(as_of),
        minimum_historical_picks_for_band=20,
        minimum_adjusted_roi=0.02,
        require_positive_expected_value=True,
    )
    assert len(admitted_strong) == 1
    assert summary_strong["bands"][0]["adjusted_roi"] >= 0.02


def test_anchored_distribution_symmetrizes_skewed_residuals_and_deduplicates_anchor_lines():
    """Mean-zero skewed residuals must not create artificial one-sided spread/total picks,
    and moved historical main_line captures must not skew _anchor_lines."""
    from ingestion.models import Prediction

    base = datetime(2026, 11, 1, 18, 0, tzinfo=UTC)
    # Build 40 games with mean-zero but heavily median-skewed margins:
    # 30 small negative margins (-3) and 10 large positive blowouts (+9), mean = 0, median = -3.
    history: list[Game] = []
    for i in range(40):
        margin = -3 if i % 4 != 0 else 9
        h_pts = 100 + margin
        a_pts = 100
        history.append(
            _make_game(
                f"g-{i}",
                base + timedelta(hours=4 * i),
                f"Home{i % 5}",
                f"Away{i % 5}",
                h_pts,
                a_pts,
            )
        )
    # Ensure target teams have mature history >= 8.
    for i in range(12):
        history.append(
            _make_game(
                f"eh-{i}",
                base + timedelta(days=10, hours=4 * i),
                "Pistons",
                f"Home{i % 5}",
                105,
                100,
            )
        )
        history.append(
            _make_game(
                f"ea-{i}",
                base + timedelta(days=10, hours=4 * i + 2),
                "Nuggets",
                f"Away{i % 5}",
                105,
                100,
            )
        )

    tip = base + timedelta(days=20)
    target = _make_game("pistons-nuggets", tip, "Pistons", "Nuggets")
    model = HistoryModel(
        ForecastConfig(
            min_residual_games=20,
            recalibrate_expectations=True,
            posted_line_model_weight=0.2,
            anchor_dispersion_rescale=True,
            venue_split_ratings=True,
            anchor_evidence_scaled=True,
        )
    )
    # Symmetrizing a skewed residual vector around baseline_mean == anchor_target
    # gives exact 50.0% / 50.0% probabilities.
    skewed_values = tuple([97.0] * 30 + [109.0] * 10)  # mean=100.0, median=97.0
    mature_base = type(model.baseline(target, history, Period.FULL_GAME))(
        home=50.0,
        away=50.0,
        games=len(history),
        home_team_effective_games=12.0,
        away_team_effective_games=12.0,
    )
    anchored_even = model._anchored_distribution(
        skewed_values,
        mature_base,
        100.0,
        100.0,
        League.NBA,
        Market.SPREAD,
        Period.FULL_GAME,
        base_weight=0.2,
    )
    p_above = sum(v > 100.0 for v in anchored_even) / len(anchored_even)
    p_below = sum(v < 100.0 for v in anchored_even) / len(anchored_even)
    assert p_above == pytest.approx(0.50)
    assert p_below == pytest.approx(0.50)

    # A positive-home prediction (+1.5 home margin on +1.5 spread -> expected +1.5 vs -1.5 market)
    # must select "home", never flipping to "away" from residual median skew.
    obs_old = _iso(tip - timedelta(hours=5))
    obs_new = _iso(tip - timedelta(hours=1))
    moved_snaps = [
        BookSnapshot(
            game_id=target.game_id,
            provider="theoddsapi",
            book="DraftKings",
            observed_utc=obs_old,
            market=Market.TOTAL,
            period=Period.FULL_GAME,
            line=216.5,
            over_price_decimal=1.91,
            under_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        BookSnapshot(
            game_id=target.game_id,
            provider="theoddsapi",
            book="DraftKings",
            observed_utc=obs_new,
            market=Market.TOTAL,
            period=Period.FULL_GAME,
            line=212.5,
            over_price_decimal=1.91,
            under_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        BookSnapshot(
            game_id=target.game_id,
            provider="theoddsapi",
            book="DraftKings",
            observed_utc=obs_new,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=1.5,
            home_price_decimal=1.91,
            away_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
    ]
    # _anchor_lines must deduplicate moved DraftKings TOTAL to 212.5 (not 214.5 median).
    anchors = model._anchor_lines(moved_snaps)
    assert anchors[(Market.TOTAL, Period.FULL_GAME)] == pytest.approx(212.5)
    assert anchors[(Market.SPREAD, Period.FULL_GAME)] == pytest.approx(1.5)

    # Multiple books: median uses each book's latest capture only.
    multi_snaps = [
        *moved_snaps,
        BookSnapshot(
            game_id=target.game_id,
            provider="theoddsapi",
            book="FanDuel",
            observed_utc=obs_old,
            market=Market.TOTAL,
            period=Period.FULL_GAME,
            line=210.5,
            over_price_decimal=1.91,
            under_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
    ]
    assert model._anchor_lines(multi_snaps)[(Market.TOTAL, Period.FULL_GAME)] == pytest.approx(211.5)

    # Same canonical book reported by two different providers (e.g. stale 10:46Z
    # theoddsapi quote +39.5 and fresh 21:45Z espn quote +44.5): the newer capture
    # must win rather than averaging stale and fresh quotes for the same book.
    cross_provider_snaps = [
        BookSnapshot(
            game_id=target.game_id,
            provider="theoddsapi",
            book="draftkings",
            observed_utc=obs_old,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=39.5,
            home_price_decimal=1.862,
            away_price_decimal=1.95,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        BookSnapshot(
            game_id=target.game_id,
            provider="espn",
            book="Draft Kings",
            observed_utc=obs_new,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=44.5,
            home_price_decimal=1.885,
            away_price_decimal=1.92,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
    ]
    assert model._anchor_lines(cross_provider_snaps)[(Market.SPREAD, Period.FULL_GAME)] == pytest.approx(44.5)

    pred = Prediction(
        game_id=target.game_id,
        provider="espn",
        observed_utc=obs_new,
        model="espn-bpi",
        prob_home=0.58,
        prob_away=0.42,
        expected_margin=1.5,
        expected_total=212.5,
    )
    spread_forecasts = model.lines(
        target,
        history,
        [moved_snaps[-1]],
        {"theoddsapi": True},
        prediction=pred,
    )
    assert len(spread_forecasts) == 1
    assert spread_forecasts[0].selection == "home"
    assert spread_forecasts[0].raw_probability > 0.50


def test_service_books_supersedes_stale_cross_provider_book_snapshots():
    """Live _books() drops stale earlier-in-the-day quotes for the same canonical book."""
    from dataclasses import replace

    from forecasting.service import MarketForecastService
    from ingestion.books import BookConfig
    from ingestion.store import InMemoryStore

    store = InMemoryStore()
    tip = datetime(2026, 12, 2, 2, 0, tzinfo=timezone.utc)
    game = replace(
        _make_game("nba-move", tip, "Portland Trail Blazers", "Minnesota Timberwolves"),
        league=League.NBA,
    )
    store.upsert_game(game)
    obs_stale = _iso(tip - timedelta(hours=11))
    obs_fresh = _iso(tip - timedelta(hours=1))
    snaps = [
        BookSnapshot(
            game_id=game.game_id,
            provider="theoddsapi",
            book="DraftKings",
            observed_utc=obs_stale,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=2.5,
            home_price_decimal=1.91,
            away_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        BookSnapshot(
            game_id=game.game_id,
            provider="espn",
            book="DraftKings",
            observed_utc=obs_fresh,
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            line=4.5,
            home_price_decimal=1.91,
            away_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        # Partial/empty later capture must not erase an earlier valid TOTAL quote.
        BookSnapshot(
            game_id=game.game_id,
            provider="theoddsapi",
            book="DraftKings",
            observed_utc=obs_stale,
            market=Market.TOTAL,
            period=Period.FULL_GAME,
            line=217.5,
            over_price_decimal=1.91,
            under_price_decimal=1.91,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
        BookSnapshot(
            game_id=game.game_id,
            provider="espn",
            book="DraftKings",
            observed_utc=obs_fresh,
            market=Market.TOTAL,
            period=Period.FULL_GAME,
            line=None,
            price_provenance=PriceProvenance.NAMED_BOOK,
            main_line=True,
        ),
    ]
    for snap in snaps:
        store.upsert_book_snapshot(snap)
    as_of = _iso(tip - timedelta(minutes=15))
    svc = MarketForecastService(store, League.NBA, book_config=BookConfig(prefer_main_line=True))
    live = svc._books(game, as_of_utc=as_of, historical=False)
    spreads = [s for s in live if s.market is Market.SPREAD]
    totals = [s for s in live if s.market is Market.TOTAL]
    assert len(spreads) == 1
    assert spreads[0].line == pytest.approx(4.5)
    assert spreads[0].provider == "espn"
    assert [t.line for t in totals if t.line is not None] == [217.5]




def test_service_attaches_earliest_quote_beside_the_priced_one():
    """The earliest two-sided quote per canonical book/market rides beside the priced one.

    Cross-provider captures of one book are one series; a different line at the
    earliest quote still attaches (the move is then undefined by clv.py)."""
    from dataclasses import replace

    from forecasting.service import MarketForecastService
    from ingestion.books import BookConfig
    from ingestion.store import InMemoryStore

    store = InMemoryStore()
    tip = datetime(2026, 12, 2, 2, 0, tzinfo=timezone.utc)
    game = replace(
        _make_game("nba-early", tip, "Portland Trail Blazers", "Minnesota Timberwolves"),
        league=League.NBA,
    )
    store.upsert_game(game)
    obs_open, obs_mid, obs_late = (
        _iso(tip - timedelta(hours=14)),
        _iso(tip - timedelta(hours=6)),
        _iso(tip - timedelta(hours=1)),
    )

    def snap(provider, book, observed, market, line, **prices):
        return BookSnapshot(
            game_id=game.game_id, provider=provider, book=book, observed_utc=observed,
            market=market, period=Period.FULL_GAME, line=line,
            price_provenance=PriceProvenance.NAMED_BOOK, main_line=True, **prices,
        )

    for item in [
        snap("theoddsapi", "DraftKings", obs_open, Market.SPREAD, 2.5, home_price_decimal=1.95, away_price_decimal=1.91),
        snap("espn", "Draft Kings", obs_mid, Market.SPREAD, 2.5, home_price_decimal=1.92, away_price_decimal=1.92),
        snap("espn", "Draft Kings", obs_late, Market.SPREAD, 2.5, home_price_decimal=1.90, away_price_decimal=1.95),
        snap("theoddsapi", "DraftKings", obs_open, Market.TOTAL, 222.5, over_price_decimal=1.91, under_price_decimal=1.91),
        snap("espn", "Draft Kings", obs_late, Market.TOTAL, 220.5, over_price_decimal=1.90, under_price_decimal=1.95),
        snap("theoddsapi", "FanDuel", obs_open, Market.SPREAD, 2.5, home_price_decimal=1.95, away_price_decimal=1.91),
        # A later capture at a different line is the priced quote; the move is undefined there.
        snap("espn", "FanDuel", obs_late, Market.SPREAD, 3.5, home_price_decimal=1.90, away_price_decimal=1.95),
    ]:
        store.upsert_book_snapshot(item)
    svc = MarketForecastService(store, League.NBA, book_config=BookConfig(prefer_main_line=True))
    visible = svc._visible_snapshots(game, as_of_utc=_iso(tip - timedelta(minutes=15)), historical=False)
    earliest = svc._earliest_quotes(visible)
    assert set(earliest) == {
        (Market.SPREAD, Period.FULL_GAME, "draftkings"),
        (Market.TOTAL, Period.FULL_GAME, "draftkings"),
        (Market.SPREAD, Period.FULL_GAME, "fanduel"),
    }
    assert earliest[(Market.SPREAD, Period.FULL_GAME, "draftkings")].observed_utc == obs_open
    assert earliest[(Market.SPREAD, Period.FULL_GAME, "fanduel")].observed_utc == obs_open

    priced = _spread_forecast("nba-early", _iso(tip), selection="home", observed_utc=obs_late)
    priced = replace(priced, league="NBA", book=replace(
        priced.book, provider="espn", book="Draft Kings", market="spread", period="full_game", line=2.5,
        prices={"home": 1.90, "away": 1.95},
    ))
    svc._attach_early_quotes([priced], earliest)
    assert priced.early_book == {"observed_utc": obs_open, "line": 2.5, "prices": {"home": 1.95, "away": 1.91, "draw": None, "over": None, "under": None}}
    serialized = priced.to_dict()["book"]
    assert serialized["early_observed_utc"] == obs_open
    assert serialized["early_line"] == 2.5
    assert serialized["early_side_prices"]["home"] == 1.95
    assert serialized["side_prices"]["home"] == 1.90

    # No earlier quote for this exact book/market, or the forecast is already the
    # earliest capture: nothing is attached and nothing is serialised.
    only = replace(priced, early_book=None, book=replace(priced.book, provider="espn", book="BetMGM"))
    svc._attach_early_quotes([only], earliest)
    assert only.early_book is None and "early_side_prices" not in only.to_dict()["book"]
    first = replace(priced, early_book=None, book=replace(priced.book, provider="theoddsapi", observed_utc=obs_open))
    svc._attach_early_quotes([first], earliest)
    assert first.early_book is None
