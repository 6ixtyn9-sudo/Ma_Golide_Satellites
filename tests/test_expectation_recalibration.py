from __future__ import annotations

from dataclasses import asdict
from datetime import datetime, timedelta, timezone

import pytest

from forecasting.harness import config_fingerprint
from forecasting.model import (
    LEAGUE_FORECAST_OVERRIDES,
    RECALIBRATION_MAX_SLOPE,
    ForecastConfig,
    HistoryModel,
    league_forecast_config,
)
from forecasting.service import MarketForecastService
from forecasting.types import MODEL_VERSION, id_spelling
from ingestion.models import (
    ActualResult,
    BookSnapshot,
    Game,
    GameStatus,
    League,
    Market,
    Period,
    PeriodKind,
)
from ingestion.store import InMemoryStore

UTC = timezone.utc
START = datetime(2025, 11, 3, 23, tzinfo=UTC)
# True team strengths: the league mixes elite teams with very weak ones, as in
# early-season college basketball where 40-point mismatches are routine.
STRENGTHS = [-24.0, -16.0, -8.0, 0.0, 0.0, 8.0, 16.0, 24.0]
HOME_EDGE = 3.0


def iso(value: datetime) -> str:
    return value.isoformat().replace("+00:00", "Z")


def _game(index: int, home: int, away: int, *, final: bool = True) -> Game:
    # Deterministic pseudo-noise keeps the outcome distribution non-degenerate.
    noise = float((index * 37) % 21 - 10)
    margin = STRENGTHS[home] - STRENGTHS[away] + HOME_EDGE + noise
    actual = None
    if final:
        home_score = 70.0 + margin / 2
        away_score = 70.0 - margin / 2
        actual = ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=[home_score / 4] * 4,
            away_quarters=[away_score / 4] * 4,
            home_final=home_score,
            away_final=away_score,
        )
    return Game(
        game_id=f"g{index}",
        league=League.NCAA_W,
        season="2026",
        home_team_id=f"t{home}",
        away_team_id=f"t{away}",
        home_name=f"Team {home}",
        away_name=f"Team {away}",
        scheduled_utc=iso(START + timedelta(hours=8 * index)),
        status=GameStatus.FINAL if final else GameStatus.SCHEDULED,
        actual=actual,
    )


def _season(games: int = 240) -> list[Game]:
    teams = len(STRENGTHS)
    pairs = [(h, a) for h in range(teams) for a in range(teams) if h != a]
    return [_game(index, *pairs[(index * 11) % len(pairs)]) for index in range(games)]


def _config(**overrides) -> ForecastConfig:
    return ForecastConfig(
        min_history_games=20,
        min_residual_games=20,
        residual_window=100,
        **overrides,
    )


def _mismatch_distribution(config: ForecastConfig):
    finals = _season()
    target = _game(len(finals), home=7, away=0, final=False)
    model = HistoryModel(config)
    history = model.available_history(
        finals, scheduled_utc=target.scheduled_utc, as_of_utc=target.scheduled_utc
    )
    return model, target, history, model.distribution(target, history, Period.FULL_GAME)


def test_linear_recalibration_fits_and_guards_degenerate_windows():
    fit = HistoryModel._linear_recalibration
    assert fit([0.0, 1.0, 2.0, 3.0], [2.0, 5.0, 8.0, 11.0]) == pytest.approx((2.0, 3.0))
    # No predictor spread: keep the identity slope (only re-centre).
    assert fit([4.0, 4.0, 4.0], [1.0, 2.0, 3.0]) == pytest.approx((-2.0, 1.0))
    # Negative and explosive slopes are bounded.
    assert fit([0.0, 1.0, 2.0], [3.0, 2.0, 1.0])[1] == 0.0
    assert fit([0.0, 0.01, 0.02], [0.0, 10.0, 20.0])[1] == RECALIBRATION_MAX_SLOPE


def test_recalibration_restores_compressed_mismatch_margin():
    true_margin = STRENGTHS[7] - STRENGTHS[0] + HOME_EDGE  # 51 points
    _, _, _, raw = _mismatch_distribution(_config())
    _, _, _, recalibrated = _mismatch_distribution(_config(recalibrate_expectations=True))
    assert raw is not None and recalibrated is not None
    # The averaged for/against baseline halves rating gaps.
    assert raw.baseline.margin < 0.6 * true_margin
    assert abs(recalibrated.baseline.margin - true_margin) < 0.15 * true_margin
    assert abs(recalibrated.baseline.margin - true_margin) < abs(
        raw.baseline.margin - true_margin
    )
    # Residuals are re-fitted around the recalibrated mean, not reused raw.
    assert len(recalibrated.margins) == len(raw.margins)
    centre = sorted(recalibrated.margins)[len(recalibrated.margins) // 2]
    assert abs(centre - true_margin) < 0.2 * true_margin


def _spread_probability(config: ForecastConfig, line: float) -> float:
    model, target, history, _ = _mismatch_distribution(config)
    snapshot = BookSnapshot(
        game_id=target.game_id,
        provider="espn",
        book="DraftKings",
        market=Market.SPREAD,
        period=Period.FULL_GAME,
        observed_utc=target.scheduled_utc,
        line=line,
        home_price_decimal=1.91,
        away_price_decimal=1.91,
    )
    rows = model.lines(target, history, [snapshot], {})
    assert len(rows) == 1
    return rows[0].alternative_probabilities["home"]


def test_posted_line_weight_centres_spread_between_model_and_line():
    # The posted line disagrees sharply with the model (home -20.5 vs ~51).
    line = -20.5
    pure = _spread_probability(_config(recalibrate_expectations=True), line)
    full_weight = _spread_probability(
        _config(recalibrate_expectations=True, posted_line_model_weight=1.0), line
    )
    # Zero model weight centers and symmetrizes strictly on the posted line
    # (exact 50.0% / 50.0% tie -> _select emits no artificial pick).
    model_zero, target_zero, hist_zero, _ = _mismatch_distribution(
        _config(recalibrate_expectations=True, posted_line_model_weight=0.0)
    )
    zero_snap = BookSnapshot(
        game_id=target_zero.game_id,
        provider="espn",
        book="DraftKings",
        market=Market.SPREAD,
        period=Period.FULL_GAME,
        observed_utc=target_zero.scheduled_utc,
        line=line,
        home_price_decimal=1.91,
        away_price_decimal=1.91,
    )
    assert model_zero.lines(target_zero, hist_zero, [zero_snap], {}) == []

    lightly_blended = _spread_probability(
        _config(recalibrate_expectations=True, posted_line_model_weight=0.05), line
    )
    blended = _spread_probability(
        _config(recalibrate_expectations=True, posted_line_model_weight=0.2), line
    )
    assert pure > 0.9
    assert full_weight == pytest.approx(pure)
    assert 0.50 < lightly_blended < blended < pure


def test_posted_line_model_weight_is_validated():
    with pytest.raises(ValueError, match="posted line model weight"):
        ForecastConfig(posted_line_model_weight=1.5)
    with pytest.raises(ValueError, match="posted line model weight"):
        ForecastConfig(posted_line_model_weight=-0.1)


def test_default_config_keeps_its_calibration_identity():
    legacy = asdict(ForecastConfig())
    legacy.pop("recalibrate_expectations")
    legacy.pop("posted_line_model_weight")
    legacy.pop("anchor_dispersion_rescale")
    legacy.pop("venue_split_ratings")
    legacy.pop("anchor_evidence_scaled")
    legacy.pop("opponent_adjusted_ratings")
    legacy.pop("srs_prior_games")
    legacy.pop("srs_half_life_days")
    legacy.pop("srs_unbiased_hca")
    legacy.pop("full_game_moneyline_anchor")
    expected = config_fingerprint({"model_version": id_spelling(MODEL_VERSION), **legacy})
    assert HistoryModel(ForecastConfig()).calibration_version == f"{MODEL_VERSION}-{expected}"
    assert (
        HistoryModel(league_forecast_config(League.EUROLEAGUE)).calibration_version
        == HistoryModel(ForecastConfig()).calibration_version
    )
    for league in (League.NBA, League.NCAA_M, League.NCAA_W):
        assert (
            HistoryModel(league_forecast_config(league)).calibration_version
            != HistoryModel(ForecastConfig()).calibration_version
        )


def test_league_defaults_apply_to_nba_and_backtested_college_leagues():
    assert set(LEAGUE_FORECAST_OVERRIDES) == {
        League.NBA,
        League.NCAA_W,
        League.NCAA_M,
        League.EUROLEAGUE_W,
    }
    for league in (League.NBA, League.NCAA_W, League.NCAA_M):
        config = league_forecast_config(league)
        assert config.recalibrate_expectations is True
        assert config.posted_line_model_weight == 0.2
        assert config.anchor_dispersion_rescale is True
        assert config.venue_split_ratings is True
        assert config.anchor_evidence_scaled is True
        assert config.opponent_adjusted_ratings is True
        assert config.srs_prior_games == 2.5
        assert config.srs_half_life_days == 180.0
        assert config.srs_unbiased_hca is (league in (League.NCAA_W, League.NCAA_M))
        assert config.full_game_moneyline_anchor is True
        service = MarketForecastService(InMemoryStore(), league)
        assert service.forecast_config == config
    for league in (
        League.WNBA,
        League.EUROLEAGUE,
        League.EUROLEAGUE_W,
        League.CBA,
    ):
        assert league_forecast_config(league) == ForecastConfig()
        assert MarketForecastService(InMemoryStore(), league).forecast_config == ForecastConfig()
    # Explicit settings still win over league defaults.
    assert league_forecast_config(
        League.NCAA_W, min_history_games=5, posted_line_model_weight=None
    ) == ForecastConfig(
        min_history_games=5,
        recalibrate_expectations=True,
        anchor_dispersion_rescale=True,
        venue_split_ratings=True,
        anchor_evidence_scaled=True,
        opponent_adjusted_ratings=True,
        srs_prior_games=2.5,
        srs_half_life_days=180.0,
        srs_unbiased_hca=True,
        full_game_moneyline_anchor=True,
    )


def test_posted_line_weight_anchors_once_to_main_line_across_alternate_lines():
    """Alternate lines must be priced against ONE main-line-anchored distribution.

    Previously, shifting toward each snapshot's own line stamped identical
    probabilities onto lines 1-2 points apart (2026-11-27 NCAA_M: Illinois
    176.5/177.5 both 0.592409; Hofstra 142.5/140.5 both 0.572409).
    """
    config = _config(recalibrate_expectations=True, posted_line_model_weight=0.2)
    model, target, history, _ = _mismatch_distribution(config)
    # Build spread main line (-20.5) plus alternate lines (-14.5, -26.5):
    # higher home handicap (-14.5) must have strictly higher home cover prob
    # than (-20.5), which must beat (-26.5).
    spread_snaps = [
        BookSnapshot(
            game_id=target.game_id,
            provider="espn",
            book="DraftKings",
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            observed_utc=target.scheduled_utc,
            line=line,
            home_price_decimal=1.91,
            away_price_decimal=1.91,
            main_line=(line == -20.5),
        )
        for line in (-26.5, -20.5, -14.5)
    ]
    rows = model.lines(target, history, spread_snaps, {})
    by_line = {row.line: row.alternative_probabilities["home"] for row in rows}
    assert by_line[-26.5] < by_line[-20.5] < by_line[-14.5]
    # Single-line main snapshot must produce the exact same probability as the
    # main line when alt lines are present alongside it.
    solo = model.lines(target, history, [spread_snaps[1]], {})
    assert solo[0].alternative_probabilities["home"] == pytest.approx(by_line[-20.5])

    # Same monotonicity check for TOTAL on a season with non-degenerate total
    # variance: higher threshold -> strictly higher under prob and lower over prob.
    varied_finals = []
    for idx, g in enumerate(_season()):
        assert g.actual is not None
        total_shift = float((idx * 19) % 25 - 12)
        h_final = g.actual.home_final + total_shift / 2.0
        a_final = g.actual.away_final + total_shift / 2.0
        varied_finals.append(
            Game(
                game_id=g.game_id,
                league=g.league,
                season=g.season,
                home_team_id=g.home_team_id,
                away_team_id=g.away_team_id,
                home_name=g.home_name,
                away_name=g.away_name,
                scheduled_utc=g.scheduled_utc,
                status=g.status,
                actual=ActualResult(
                    period_kind=PeriodKind.QUARTERS,
                    home_quarters=[h_final / 4] * 4,
                    away_quarters=[a_final / 4] * 4,
                    home_final=h_final,
                    away_final=a_final,
                ),
            )
        )
    t_target = _game(len(varied_finals), home=7, away=0, final=False)
    t_history = model.available_history(
        varied_finals, scheduled_utc=t_target.scheduled_utc, as_of_utc=t_target.scheduled_utc
    )
    total_snaps = [
        BookSnapshot(
            game_id=t_target.game_id,
            provider="espn",
            book="DraftKings",
            market=Market.TOTAL,
            period=Period.FULL_GAME,
            observed_utc=t_target.scheduled_utc,
            line=line,
            over_price_decimal=1.91,
            under_price_decimal=1.91,
            main_line=(line == 140.5),
        )
        for line in (134.5, 140.5, 146.5)
    ]
    t_rows = model.lines(t_target, t_history, total_snaps, {})
    under_by_line = {row.line: row.alternative_probabilities["under"] for row in t_rows}
    over_by_line = {row.line: row.alternative_probabilities["over"] for row in t_rows}
    assert under_by_line[134.5] < under_by_line[140.5] < under_by_line[146.5]
    assert over_by_line[134.5] > over_by_line[140.5] > over_by_line[146.5]


def test_anchored_dispersion_scale_matches_orthogonal_variance_bounds():
    scale_fn = HistoryModel._anchored_dispersion_scale
    # Symmetric values around 0 with exact std = 14.5
    wide = [-14.5, 14.5] * 25
    # w=1.0 -> identity (no anchoring)
    assert scale_fn(wide, 0.0, 10.7, 1.0) == pytest.approx(1.0)
    # w=0.0 -> shrinks exactly to market sigma prior (10.7 / 14.5)
    assert scale_fn(wide, 0.0, 10.7, 0.0) == pytest.approx(10.7 / 14.5)
    # w=0.2 -> sqrt((1 - 0.04)*10.7^2 + 0.04*14.5^2) / 14.5; never drops below sigma_market!
    expected_sigma = ((1.0 - 0.04) * (10.7**2) + 0.04 * (14.5**2)) ** 0.5
    assert expected_sigma > 10.7
    assert scale_fn(wide, 0.0, 10.7, 0.2) == pytest.approx(expected_sigma / 14.5)
    # Tighter residual window (sigma_raw = 6.0 <= 10.7): never inflated above 1.0
    tight = [-6.0, 6.0] * 25
    assert scale_fn(tight, 0.0, 10.7, 0.2) == pytest.approx(1.0)


def test_anchor_dispersion_rescale_tightens_noisy_college_alt_line_tails():
    """High-noise college seasons must not price far alt lines with raw-rating width."""
    noisy_finals = []
    for idx, g in enumerate(_season()):
        assert g.actual is not None
        # Add wide margin noise (~17-point std) to mimic noisy early-season NCAA ratings.
        extra = float(((idx * 43) % 51) - 25)
        h_final = g.actual.home_final + extra / 2.0
        a_final = g.actual.away_final - extra / 2.0
        noisy_finals.append(
            Game(
                game_id=g.game_id,
                league=League.NCAA_M,
                season=g.season,
                home_team_id=g.home_team_id,
                away_team_id=g.away_team_id,
                home_name=g.home_name,
                away_name=g.away_name,
                scheduled_utc=g.scheduled_utc,
                status=g.status,
                actual=ActualResult(
                    period_kind=PeriodKind.QUARTERS,
                    home_quarters=[h_final / 4] * 4,
                    away_quarters=[a_final / 4] * 4,
                    home_final=h_final,
                    away_final=a_final,
                ),
            )
        )
    target = Game(
        game_id="g_target",
        league=League.NCAA_M,
        season="2026",
        home_team_id="t4",
        away_team_id="t3",
        home_name="Team 4",
        away_name="Team 3",
        scheduled_utc=iso(START + timedelta(hours=8 * len(noisy_finals))),
        status=GameStatus.SCHEDULED,
    )
    snaps = [
        BookSnapshot(
            game_id=target.game_id,
            provider="espn",
            book="DraftKings",
            market=Market.SPREAD,
            period=Period.FULL_GAME,
            observed_utc=target.scheduled_utc,
            line=line,
            home_price_decimal=1.91,
            away_price_decimal=1.91,
            main_line=(line == -4.5),
        )
        for line in (-14.5, -4.5, 5.5)
    ]
    unscaled_cfg = _config(
        recalibrate_expectations=True,
        posted_line_model_weight=0.2,
        anchor_dispersion_rescale=False,
    )
    scaled_cfg = _config(
        recalibrate_expectations=True,
        posted_line_model_weight=0.2,
        anchor_dispersion_rescale=True,
    )
    unscaled_model = HistoryModel(unscaled_cfg)
    scaled_model = HistoryModel(scaled_cfg)
    history = unscaled_model.available_history(
        noisy_finals, scheduled_utc=target.scheduled_utc, as_of_utc=target.scheduled_utc
    )
    unscaled_rows = {
        row.line: row.alternative_probabilities["home"]
        for row in unscaled_model.lines(target, history, snaps, {})
    }
    scaled_rows = {
        row.line: row.alternative_probabilities["home"]
        for row in scaled_model.lines(target, history, snaps, {})
    }
    # Alt-line monotonicity holds after rescaling.
    assert scaled_rows[-14.5] < scaled_rows[-4.5] < scaled_rows[5.5]
    # Far tail alt lines move away from 0.5 (less inflated tail mass).
    assert scaled_rows[-14.5] < unscaled_rows[-14.5]
    assert scaled_rows[5.5] > unscaled_rows[5.5]
    # Calibration version changes for scaled vs unscaled so cohorts stay separated.
    assert scaled_model.calibration_version != unscaled_model.calibration_version


def test_venue_split_ratings_captures_home_road_asymmetry_and_matches_indexed_path():
    """Venue-split ratings separate home-fortress vs road-weak teams, match
    bit-for-bit across list and indexed _HistoryView paths, stay neutral on
    neutral sites, and fall back identically to overall ratings on cold start."""
    from forecasting.model import ANCHOR_MARKET_SIGMA_PRIORS, _HistoryView

    assert League.NBA in ANCHOR_MARKET_SIGMA_PRIORS
    nba_margin_sd, nba_total_sd = ANCHOR_MARKET_SIGMA_PRIORS[League.NBA]
    assert 10.0 <= nba_margin_sd <= 14.0
    assert 12.0 <= nba_total_sd <= 18.0

    def _mk_final(
        gid: str, dt: str, home: str, away: str, h_pts: int, a_pts: int
    ) -> Game:
        return Game(
            game_id=gid,
            league=League.NBA,
            season="2025-26",
            scheduled_utc=dt,
            home_team_id=home,
            away_team_id=away,
            home_name=home,
            away_name=away,
            status=GameStatus.FINAL,
            actual=ActualResult(
                period_kind=PeriodKind.QUARTERS,
                home_quarters=[h_pts / 4.0] * 4,
                away_quarters=[a_pts / 4.0] * 4,
                home_final=h_pts,
                away_final=a_pts,
            ),
        )

    # Realistic NBA-like league with normal +4 HCA background games (102-98),
    # plus "Fortress" (+20 at home 110-90, -20 on the road 90-110 -> 100/100 overall)
    # and "Normal" (+4 at home 102-98, -4 on the road 98-102 -> 100/100 overall).
    history_games = []
    base = datetime(2026, 1, 1, 19, 0, tzinfo=timezone.utc)
    for idx in range(6):
        dt_h = (base + timedelta(days=idx * 2)).strftime("%Y-%m-%dT%H:%M:%SZ")
        dt_a = (base + timedelta(days=idx * 2 + 1)).strftime("%Y-%m-%dT%H:%M:%SZ")
        # Fortress at home: 110-90; on the road: 90-110
        history_games.append(_mk_final(f"fh-{idx}", dt_h, "Fortress", f"OppA{idx}", 110, 90))
        history_games.append(_mk_final(f"fa-{idx}", dt_a, f"OppB{idx}", "Fortress", 110, 90))
        # Normal at home: 102-98; on the road: 98-102
        history_games.append(_mk_final(f"nh-{idx}", dt_h, "Normal", f"OppC{idx}", 102, 98))
        history_games.append(_mk_final(f"na-{idx}", dt_a, f"OppD{idx}", "Normal", 102, 98))
        # Background normal league games (+4 HCA) so league HCA stays realistic (~+5-6)
        history_games.append(_mk_final(f"bg1-{idx}", dt_h, f"BgH{idx}", f"BgA{idx}", 102, 98))
        history_games.append(_mk_final(f"bg2-{idx}", dt_a, f"BgA{idx}", f"BgH{idx}", 102, 98))

    target_dt = (base + timedelta(days=30)).strftime("%Y-%m-%dT%H:%M:%SZ")
    fortress_home = Game(
        game_id="target-fh",
        league=League.NBA,
        season="2025-26",
        scheduled_utc=target_dt,
        home_team_id="Fortress",
        away_team_id="Normal",
        home_name="Fortress",
        away_name="Normal",
        status=GameStatus.SCHEDULED,
    )
    fortress_away = Game(
        game_id="target-fa",
        league=League.NBA,
        season="2025-26",
        scheduled_utc=target_dt,
        home_team_id="Normal",
        away_team_id="Fortress",
        home_name="Normal",
        away_name="Fortress",
        status=GameStatus.SCHEDULED,
    )
    neutral_game = Game(
        game_id="target-neutral",
        league=League.NBA,
        season="2025-26",
        scheduled_utc=target_dt,
        home_team_id="Fortress",
        away_team_id="Normal",
        home_name="Fortress",
        away_name="Normal",
        status=GameStatus.SCHEDULED,
        evidence={"espn": {"scoreboard": {"neutral_site": True}}},
    )

    flat_model = HistoryModel(ForecastConfig(venue_split_ratings=False))
    split_model = HistoryModel(ForecastConfig(venue_split_ratings=True))
    view = split_model.available_history(
        history_games, scheduled_utc=target_dt, as_of_utc=target_dt
    )
    assert isinstance(view, _HistoryView)

    # 1. Indexed vs unindexed numerical parity (within 1e-12 IEEE-754 sum order) under venue_split_ratings=True.
    b_fh_list = split_model.baseline(fortress_home, history_games, Period.FULL_GAME)
    b_fh_view = split_model.baseline(fortress_home, view, Period.FULL_GAME)
    assert b_fh_list is not None and b_fh_view is not None
    assert b_fh_list.home == pytest.approx(b_fh_view.home, abs=1e-12)
    assert b_fh_list.away == pytest.approx(b_fh_view.away, abs=1e-12)
    assert b_fh_list.games == b_fh_view.games
    assert b_fh_list.home_team_effective_games == pytest.approx(
        b_fh_view.home_team_effective_games, abs=1e-12
    )
    assert b_fh_list.away_team_effective_games == pytest.approx(
        b_fh_view.away_team_effective_games, abs=1e-12
    )

    b_fa_list = split_model.baseline(fortress_away, history_games, Period.FULL_GAME)
    b_fa_view = split_model.baseline(fortress_away, view, Period.FULL_GAME)
    assert b_fa_list is not None and b_fa_view is not None
    assert b_fa_list.home == pytest.approx(b_fa_view.home, abs=1e-12)
    assert b_fa_list.away == pytest.approx(b_fa_view.away, abs=1e-12)
    assert b_fa_list.games == b_fa_view.games

    # 2. Flat model barely separates Fortress hosting Balanced vs Balanced hosting Fortress
    # (only tiny recency tilt between identical 100/100 overall ratings), whereas the
    # venue-split model strongly rewards Fortress at home AND penalizes Fortress on the road!
    flat_fh = flat_model.baseline(fortress_home, history_games, Period.FULL_GAME)
    flat_fa = flat_model.baseline(fortress_away, history_games, Period.FULL_GAME)
    assert flat_fh is not None and flat_fa is not None
    assert abs(flat_fh.margin - flat_fa.margin) < 0.5

    # 3. Venue-split model adds clear empirical-Bayes venue signal on BOTH
    # Fortress-at-home and Normal-hosting-Fortress (because Fortress is +20 at
    # home and -20 on the road, shrunk conservatively toward team_prior_games).
    assert b_fh_list.margin > flat_fh.margin + 1.0
    assert b_fa_list.margin > flat_fa.margin + 1.0

    # 4. Neutral site disables venue splits (matches flat neutral baseline exactly).
    split_neutral = split_model.baseline(neutral_game, view, Period.FULL_GAME)
    flat_neutral = flat_model.baseline(neutral_game, view, Period.FULL_GAME)
    assert split_neutral is not None and flat_neutral is not None
    assert split_neutral.margin == pytest.approx(flat_neutral.margin, abs=1e-9)
    assert split_neutral.total == pytest.approx(flat_neutral.total, abs=1e-9)

    # 5. Cold start (unseen teams with 0 venue games) reduces identically to flat baseline.
    cold_game = Game(
        game_id="target-cold",
        league=League.NBA,
        season="2025-26",
        scheduled_utc=target_dt,
        home_team_id="NewTeamA",
        away_team_id="NewTeamB",
        home_name="NewTeamA",
        away_name="NewTeamB",
        status=GameStatus.SCHEDULED,
    )
    assert split_model.baseline(cold_game, view, Period.FULL_GAME) == flat_model.baseline(
        cold_game, view, Period.FULL_GAME
    )


def test_full_game_moneyline_anchor_anchors_period_winner_and_service():
    """Patch 1: full_game_moneyline_anchor=True anchors FULL_GAME moneyline via spread snapshots."""
    history = [_game(i, i % len(STRENGTHS), (i + 3) % len(STRENGTHS)) for i in range(60)]
    target_dt = iso(START + timedelta(days=90))
    # Even teams with near-zero history signal should track a +22.5 home underdog
    # book spread when full_game_moneyline_anchor=True, instead of pricing a +22.5
    # dog near ~50%.
    target_game = Game(
        game_id="target-ml-anchor",
        league=League.NCAA_W,
        season="2025-26",
        scheduled_utc=target_dt,
        home_team_id="Underdog",
        away_team_id="Juggernaut",
        home_name="Underdog",
        away_name="Juggernaut",
        status=GameStatus.SCHEDULED,
    )
    spread_quote = BookSnapshot(
        game_id="target-ml-anchor",
        provider="espn",
        book="DraftKings",
        market=Market.SPREAD,
        period=Period.FULL_GAME,
        line=22.5,
        home_price_decimal=1.91,
        away_price_decimal=1.91,
        main_line=True,
        observed_utc=target_dt,
        pre_match=True,
    )
    ml_quote = BookSnapshot(
        game_id="target-ml-anchor",
        provider="espn",
        book="DraftKings",
        market=Market.MONEYLINE,
        period=Period.FULL_GAME,
        line=None,
        home_price_decimal=23.0,
        away_price_decimal=1.02,
        main_line=True,
        observed_utc=target_dt,
        pre_match=True,
    )
    h1_ml_quote = BookSnapshot(
        game_id="target-ml-anchor",
        provider="espn",
        book="DraftKings",
        market=Market.MONEYLINE,
        period=Period.H1,
        line=None,
        home_price_decimal=12.0,
        away_price_decimal=1.05,
        main_line=True,
        observed_utc=target_dt,
        pre_match=True,
    )

    unanchored = HistoryModel(
        ForecastConfig(posted_line_model_weight=0.2, full_game_moneyline_anchor=False)
    )
    anchored = HistoryModel(
        ForecastConfig(posted_line_model_weight=0.2, full_game_moneyline_anchor=True)
    )

    unanchored_fg = unanchored.period_winner(
        target_game, history, [ml_quote], {}, period=Period.FULL_GAME, anchor_books=(spread_quote,)
    )
    anchored_fg = anchored.period_winner(
        target_game, history, [ml_quote], {}, period=Period.FULL_GAME, anchor_books=(spread_quote,)
    )
    assert len(unanchored_fg) == 1 and len(anchored_fg) == 1
    assert unanchored_fg[0].alternative_probabilities["home"] > 0.45
    assert anchored_fg[0].alternative_probabilities["home"] < 0.25
    assert anchored_fg[0].selection == "away"
    assert anchored_fg[0].raw_probability > 0.75

    # Half-period period_winner must NOT use full-game spread anchoring.
    unanchored_h1 = unanchored.period_winner(
        target_game, history, [h1_ml_quote], {}, period=Period.H1, anchor_books=(spread_quote,)
    )
    anchored_h1 = anchored.period_winner(
        target_game, history, [h1_ml_quote], {}, period=Period.H1, anchor_books=(spread_quote,)
    )
    assert len(unanchored_h1) == 1 and len(anchored_h1) == 1
    assert anchored_h1[0].alternative_probabilities["home"] == pytest.approx(
        unanchored_h1[0].alternative_probabilities["home"], abs=1e-12
    )

    # Give Underdog a back-to-back yesterday and Juggernaut 5 days rest so
    # MarketForecastService emits BOTH base and context FULL_GAME moneyline surfaces.
    b2b_game = Game(
        game_id="hist-b2b-underdog",
        league=League.NCAA_W,
        season="2025-26",
        scheduled_utc=iso(START + timedelta(days=89)),
        home_team_id="Underdog",
        away_team_id="t1",
        home_name="Underdog",
        away_name="Team 1",
        status=GameStatus.FINAL,
        actual=ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=[16.0, 16.0, 16.0, 17.0],
            away_quarters=[17.0, 17.0, 18.0, 18.0],
            home_final=65.0,
            away_final=70.0,
        ),
    )
    rested_game = Game(
        game_id="hist-rested-juggernaut",
        league=League.NCAA_W,
        season="2025-26",
        scheduled_utc=iso(START + timedelta(days=85)),
        home_team_id="Juggernaut",
        away_team_id="t2",
        home_name="Juggernaut",
        away_name="Team 2",
        status=GameStatus.FINAL,
        actual=ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=[21.0, 21.0, 21.0, 22.0],
            away_quarters=[15.0, 15.0, 15.0, 15.0],
            home_final=85.0,
            away_final=60.0,
        ),
    )
    service_history = [*history, b2b_game, rested_game]

    # End-to-end MarketForecastService on NCAA_W and NBA (with context) passes
    # full_game_spread_books to both base and context FULL_GAME moneyline calls.
    from forecasting.context_adjustment import ContextAdjustment
    from forecasting.model import CONTEXT_SOURCE

    store = InMemoryStore()
    for g in (*service_history, target_game):
        store.upsert_game(g)
    for snap in (spread_quote, ml_quote):
        store.upsert_book_snapshot(snap, frozen=True)
    service = MarketForecastService(store, League.NCAA_W)
    forecasts = service._generate(
        target_game, service_history, as_of_utc=target_dt, historical=False
    )
    ml_fg = [
        f
        for f in forecasts
        if f.market == Market.MONEYLINE.value and f.period == Period.FULL_GAME.value
    ]
    assert {f.source for f in ml_fg} == {"team_history_empirical"}
    for f in ml_fg:
        assert f.selection == "away"
        assert f.raw_probability > 0.75
        assert f.alternative_probabilities["home"] < 0.25

    # Also verify context surface receives anchor_books on NBA.
    nba_target = Game(
        game_id="target-ml-anchor",
        league=League.NBA,
        season="2025-26",
        scheduled_utc=target_dt,
        home_team_id="Underdog",
        away_team_id="Juggernaut",
        home_name="Underdog",
        away_name="Juggernaut",
        status=GameStatus.SCHEDULED,
    )
    nba_service = MarketForecastService(store, League.NBA)
    nba_service._context_adjustment = lambda game, finals, *, as_of_utc: ContextAdjustment(
        home_scale=0.96,
        away_scale=1.0,
        home_evidence={"reason": "test"},
        away_evidence={},
    )
    nba_forecasts = nba_service._generate(
        nba_target, service_history, as_of_utc=target_dt, historical=False
    )
    nba_ml_fg = [
        f
        for f in nba_forecasts
        if f.market == Market.MONEYLINE.value and f.period == Period.FULL_GAME.value
    ]
    assert {f.source for f in nba_ml_fg} == {"team_history_empirical", CONTEXT_SOURCE}
    for f in nba_ml_fg:
        assert f.selection == "away"
        assert f.raw_probability > 0.75
        assert f.alternative_probabilities["home"] < 0.25




