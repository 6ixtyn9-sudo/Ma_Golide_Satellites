from __future__ import annotations

from datetime import datetime, timedelta, timezone
import math
import random

import pytest

from forecasting.model import (
    ForecastConfig,
    HistoryModel,
    _HistoryView,
    _IndexedHistory,
    league_forecast_config,
)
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

UTC = timezone.utc
START = datetime(2026, 11, 1, 20, tzinfo=UTC)


def _iso(dt: datetime) -> str:
    return dt.isoformat().replace("+00:00", "Z")


def _make_game(
    game_id: str,
    home: str,
    away: str,
    scheduled_utc: datetime,
    *,
    home_score: float | None = None,
    away_score: float | None = None,
    league: League = League.NCAA_M,
    neutral: bool = False,
    quarters: tuple[list[float], list[float]] | None = None,
) -> Game:
    actual = None
    if home_score is not None and away_score is not None:
        if quarters is not None:
            hq, aq = quarters
        else:
            hq = [home_score / 4.0] * 4
            aq = [away_score / 4.0] * 4
        actual = ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=hq,
            away_quarters=aq,
            home_final=home_score,
            away_final=away_score,
        )
    evidence = {"espn": {"scoreboard": {"neutral_site": neutral}}}
    return Game(
        game_id=game_id,
        league=league,
        season="2026-27",
        home_team_id=home.lower().replace(" ", "_"),
        away_team_id=away.lower().replace(" ", "_"),
        home_name=home,
        away_name=away,
        scheduled_utc=_iso(scheduled_utc),
        status=GameStatus.FINAL if actual is not None else GameStatus.SCHEDULED,
        actual=actual,
        evidence=evidence,
    )


def _tiered_college_schedule() -> tuple[list[Game], Game]:
    """Two-tier college league where intra-conference raw PPG hides a 36-point gap.

    Elite Conference (teams E0..E5, true net +18, led by UConn at +22) and
    Weak Conference (teams W0..W5, true net -18, anchored by Rider at -18)
    play mostly within their own tier, bridged by cross-conference games.
    """
    rng = random.Random(42)
    elite = ["UConn", "Duke", "Houston", "Kansas", "Purdue", "Gonzaga"]
    weak = ["Rider", "Siena", "Marist", "Canisius", "Niagara", "Manhattan"]
    true_off = {
        "UConn": 11.0,
        "Duke": 9.5,
        "Houston": 8.5,
        "Kansas": 9.0,
        "Purdue": 9.0,
        "Gonzaga": 8.5,
        "Rider": -9.0,
        "Siena": -9.0,
        "Marist": -9.5,
        "Canisius": -9.5,
        "Niagara": -10.0,
        "Manhattan": -10.0,
    }
    true_def = {
        "UConn": -11.0,
        "Duke": -9.5,
        "Houston": -9.5,
        "Kansas": -9.0,
        "Purdue": -8.5,
        "Gonzaga": -8.5,
        "Rider": 9.0,
        "Siena": 9.5,
        "Marist": 9.5,
        "Canisius": 10.0,
        "Niagara": 9.5,
        "Manhattan": 10.0,
    }
    hca = 3.5
    games: list[Game] = []
    idx = 0
    # 16 rounds of intra-conference play + periodic cross-conference bridge games
    # (excluding UConn-vs-Rider directly, so SOS must infer the gap transitively!).
    for rnd in range(16):
        ts = START + timedelta(days=rnd * 3)
        # Intra-conference matchups
        for group in (elite, weak):
            order = list(group)
            rng.shuffle(order)
            for k in range(0, len(order), 2):
                h, a = order[k], order[k + 1]
                noise_m = rng.gauss(0.0, 4.0)
                noise_t = rng.gauss(0.0, 5.0)
                eh = 73.0 + true_off[h] + true_def[a] + 0.5 * hca
                ea = 73.0 + true_off[a] + true_def[h] - 0.5 * hca
                yh = round(eh + 0.5 * (noise_t + noise_m), 1)
                ya = round(ea + 0.5 * (noise_t - noise_m), 1)
                games.append(
                    _make_game(
                        f"g{idx}",
                        h,
                        a,
                        ts + timedelta(hours=(idx % 4)),
                        home_score=yh,
                        away_score=ya,
                    )
                )
                idx += 1
        # Two cross-conference bridge games per round (never UConn vs Rider)
        for b in range(2):
            h = elite[(rnd + b + 1) % (len(elite) - 1) + 1]
            a = weak[(rnd + b + 1) % (len(weak) - 1) + 1]
            if rnd % 2 == 1:
                h, a = a, h
            noise_m = rng.gauss(0.0, 4.0)
            noise_t = rng.gauss(0.0, 5.0)
            eh = 73.0 + true_off[h] + true_def[a] + 0.5 * hca
            ea = 73.0 + true_off[a] + true_def[h] - 0.5 * hca
            yh = round(eh + 0.5 * (noise_t + noise_m), 1)
            ya = round(ea + 0.5 * (noise_t - noise_m), 1)
            games.append(
                _make_game(
                    f"g{idx}",
                    h,
                    a,
                    ts + timedelta(hours=5 + b),
                    home_score=yh,
                    away_score=ya,
                )
            )
            idx += 1

    games.sort(key=lambda g: g.scheduled_utc)
    target = _make_game(
        "target_uconn_rider",
        "UConn",
        "Rider",
        START + timedelta(days=52),
    )
    return games, target


def test_opponent_adjusted_ratings_resolves_cross_conference_sos_mismatch():
    """Ridge-SRS recovers transitive conference-tier strength gaps that raw PPG misses.

    Under raw unadjusted PPG, UConn (winning tough Big East games by ~+4) and
    Rider (beating weak MAAC peers by ~+1) look only a few points apart, which
    causes posted-line anchoring to fade UConn -41.5 and back Rider.
    Opponent-adjusted Ridge-SRS propagates strength through bridge games and
    recovers the ~+43.5 true matchup margin.
    """
    games, target = _tiered_college_schedule()

    raw_model = HistoryModel(
        ForecastConfig(
            recalibrate_expectations=True,
            posted_line_model_weight=0.2,
            anchor_dispersion_rescale=True,
            venue_split_ratings=True,
            anchor_evidence_scaled=True,
            opponent_adjusted_ratings=False,
        )
    )
    srs_model = HistoryModel(league_forecast_config(League.NCAA_M))

    raw_hist = raw_model.available_history(
        games, scheduled_utc=target.scheduled_utc, as_of_utc=target.scheduled_utc
    )
    srs_hist = srs_model.available_history(
        games, scheduled_utc=target.scheduled_utc, as_of_utc=target.scheduled_utc
    )

    raw_base = raw_model.baseline(target, raw_hist, Period.FULL_GAME)
    srs_base = srs_model.baseline(target, srs_hist, Period.FULL_GAME)
    assert raw_base is not None and srs_base is not None

    # Raw PPG is SOS-blind (sees only a small intra-conference margin gap);
    # Ridge-SRS recovers the transitive conference mismatch and walk-forward
    # OLS restores the full ~+40 matchup scale.
    assert raw_base.margin < 10.0
    assert srs_base.margin > 25.0
    assert srs_base.margin - raw_base.margin > 20.0

    # End-to-end spread pricing against an efficient UConn -41.5 line:
    # raw PPG hits the anchor ceiling and emits an aggressive Rider underdog fade,
    # whereas SRS aligns near the market spread with no bogus blowout fade.
    spread_snap = BookSnapshot(
        game_id=target.game_id,
        provider="espn",
        book="DraftKings",
        market=Market.SPREAD,
        period=Period.FULL_GAME,
        observed_utc=target.scheduled_utc,
        line=-41.5,
        home_price_decimal=1.91,
        away_price_decimal=1.91,
        main_line=True,
    )
    (raw_fc,) = raw_model.lines(target, raw_hist, [spread_snap], {})
    srs_dist = srs_model.distribution(target, srs_hist, Period.FULL_GAME)
    srs_lines = srs_model.lines(target, srs_hist, [spread_snap], {})

    assert raw_fc.expected_margin is not None
    assert raw_fc.expected_margin < 10.0
    assert srs_dist is not None
    assert srs_dist.baseline.margin > 35.0
    assert raw_fc.selection == "away"
    assert raw_fc.alternative_probabilities["away"] > 0.60
    # Either SRS aligns so tightly with -41.5 that symmetrized probabilities tie at 50/50
    # (no bogus side selected), or any slight residual tilt stays < 0.55 away.
    assert not srs_lines or srs_lines[0].alternative_probabilities["away"] < 0.55
    assert abs(srs_dist.baseline.margin - 43.5) < abs(raw_fc.expected_margin - 43.5)


def test_opponent_adjusted_ratings_indexed_unindexed_and_window_parity():
    """Warm-started indexed, backwards live-scan, sliding-window, and unindexed
    paths must match to numerical precision across baseline, distribution,
    lines, and highest_quarter."""
    games, target = _tiered_college_schedule()
    # Give distinct quarter shapes so highest_quarter is non-trivial.
    varied_games: list[Game] = []
    for i, g in enumerate(games):
        assert g.actual is not None
        hf = g.actual.home_final
        af = g.actual.away_final
        q_bump = float((i % 4) * 1.5)
        hq = [hf * 0.24, hf * 0.26, hf * 0.23, hf * 0.27]
        aq = [af * 0.25 + q_bump, af * 0.25, af * 0.25 - q_bump, af * 0.25]
        varied_games.append(
            _make_game(
                g.game_id,
                g.home_name,
                g.away_name,
                datetime.fromisoformat(g.scheduled_utc.replace("Z", "+00:00")),
                home_score=sum(hq),
                away_score=sum(aq),
                quarters=(hq, aq),
            )
        )

    cfg = league_forecast_config(League.NCAA_M)
    model = HistoryModel(cfg)
    index = _IndexedHistory(varied_games, cfg.recent_half_life_games)

    # 1. Forward warm-started indexed replay vs unindexed cold-start parity.
    for end in (30, 55, 85, len(varied_games)):
        view = _HistoryView(index, 0, end)
        plain = varied_games[:end]
        b_idx = model.baseline(target, view, Period.FULL_GAME)
        b_raw = model.baseline(target, plain, Period.FULL_GAME)
        assert b_idx is not None and b_raw is not None
        assert b_idx.home == pytest.approx(b_raw.home, abs=1e-8)
        assert b_idx.away == pytest.approx(b_raw.away, abs=1e-8)
        assert b_idx.home_team_effective_games == pytest.approx(
            b_raw.home_team_effective_games, abs=1e-8
        )
        assert b_idx.away_team_effective_games == pytest.approx(
            b_raw.away_team_effective_games, abs=1e-8
        )

    # 2. Backwards scan (end < accum.cursor, mimicking live residual window scan).
    for end in (len(varied_games) - 5, 70, 40):
        view = _HistoryView(index, 0, end)
        plain = varied_games[:end]
        b_idx = model.baseline(target, view, Period.FULL_GAME)
        b_raw = model.baseline(target, plain, Period.FULL_GAME)
        assert b_idx is not None and b_raw is not None
        assert b_idx.home == pytest.approx(b_raw.home, abs=1e-8)
        assert b_idx.away == pytest.approx(b_raw.away, abs=1e-8)

    # 3. Sliding window (start > 0) parity.
    view_win = _HistoryView(index, 25, len(varied_games))
    plain_win = varied_games[25:]
    b_win_idx = model.baseline(target, view_win, Period.FULL_GAME)
    b_win_raw = model.baseline(target, plain_win, Period.FULL_GAME)
    assert b_win_idx is not None and b_win_raw is not None
    assert b_win_idx.home == pytest.approx(b_win_raw.home, abs=1e-8)
    assert b_win_idx.away == pytest.approx(b_win_raw.away, abs=1e-8)

    # 4. Full distribution, lines, and highest_quarter parity.
    full_view = _HistoryView(index, 0, len(varied_games))
    d_idx = model.distribution(target, full_view, Period.FULL_GAME)
    d_raw = model.distribution(target, varied_games, Period.FULL_GAME)
    assert d_idx is not None and d_raw is not None
    assert d_idx.baseline.margin == pytest.approx(d_raw.baseline.margin, abs=1e-7)
    assert d_idx.baseline.total == pytest.approx(d_raw.baseline.total, abs=1e-7)
    assert d_idx.margins == pytest.approx(d_raw.margins, abs=1e-7)
    assert d_idx.totals == pytest.approx(d_raw.totals, abs=1e-7)

    snap = BookSnapshot(
        game_id=target.game_id,
        provider="espn",
        book="DraftKings",
        market=Market.SPREAD,
        period=Period.FULL_GAME,
        observed_utc=target.scheduled_utc,
        line=-40.5,
        home_price_decimal=1.91,
        away_price_decimal=1.91,
        main_line=True,
    )
    (l_idx,) = model.lines(target, full_view, [snap], {})
    (l_raw,) = model.lines(target, varied_games, [snap], {})
    assert l_idx.raw_probability == pytest.approx(l_raw.raw_probability, abs=1e-9)
    assert l_idx.expected_margin == pytest.approx(l_raw.expected_margin, abs=1e-7)

    hq_idx = model.highest_quarter(target, full_view)
    hq_raw = model.highest_quarter(target, varied_games)
    assert len(hq_idx) == len(hq_raw) == 1
    assert hq_idx[0].alternative_probabilities == pytest.approx(
        hq_raw[0].alternative_probabilities, abs=1e-9
    )


def test_opponent_adjusted_ratings_strict_no_lookahead_and_snapshot_immutability():
    """Advancing the incremental SRS accumulator to future games must never
    mutate cached earlier solutions or leak post-cutoff games into forecasts."""
    games, _ = _tiered_college_schedule()
    split = 80
    cutoff_target = _make_game(
        "mid_target",
        "UConn",
        "Rider",
        datetime.fromisoformat(games[split].scheduled_utc.replace("Z", "+00:00")),
    )
    cfg = league_forecast_config(League.NCAA_M)
    model = HistoryModel(cfg)

    # Forecast using only games strictly before the target.
    past_only = games[:split]
    hist_past = model.available_history(
        past_only,
        scheduled_utc=cutoff_target.scheduled_utc,
        as_of_utc=cutoff_target.scheduled_utc,
    )
    base_before = model.baseline(cutoff_target, hist_past, Period.FULL_GAME)
    dist_before = model.distribution(cutoff_target, hist_past, Period.FULL_GAME)
    assert base_before is not None and dist_before is not None

    # Now append extreme future blowouts (including within the 4h lag window)
    # and advance the SAME _IndexedHistory past them.
    future_mutated = list(past_only)
    target_dt = datetime.fromisoformat(cutoff_target.scheduled_utc.replace("Z", "+00:00"))
    future_mutated.append(
        _make_game(
            "within_lag",
            "Rider",
            "UConn",
            target_dt - timedelta(hours=2),
            home_score=140.0,
            away_score=40.0,
        )
    )
    for k in range(10):
        future_mutated.append(
            _make_game(
                f"future_{k}",
                "Rider",
                "UConn",
                target_dt + timedelta(days=k + 1),
                home_score=150.0,
                away_score=30.0,
            )
        )
    future_mutated.sort(key=lambda g: g.scheduled_utc)

    index = _IndexedHistory(future_mutated, cfg.recent_half_life_games)
    early_view = _HistoryView(index, 0, len(hist_past))
    # First solve at early_view, then advance accumulator all the way to the end.
    early_base_1 = model.baseline(cutoff_target, early_view, Period.FULL_GAME)
    late_target = _make_game("late_target", "UConn", "Rider", target_dt + timedelta(days=20))
    _ = model.baseline(late_target, _HistoryView(index, 0, len(future_mutated)), Period.FULL_GAME)
    # Re-query early_view after advancing accumulator: must be bit-identical!
    early_base_2 = model.baseline(cutoff_target, early_view, Period.FULL_GAME)
    assert early_base_1 == early_base_2

    # And available_history over the combined list must ignore future/lag games.
    hist_combined = model.available_history(
        future_mutated,
        scheduled_utc=cutoff_target.scheduled_utc,
        as_of_utc=cutoff_target.scheduled_utc,
    )
    base_after = model.baseline(cutoff_target, hist_combined, Period.FULL_GAME)
    dist_after = model.distribution(cutoff_target, hist_combined, Period.FULL_GAME)
    assert base_after == base_before
    assert dist_after == dist_before


def test_opponent_adjusted_venue_split_avoids_sos_contamination_and_captures_altitude():
    """Neutral sites get 0 HCA; cupcakes at home do not inflate venue delta;
    genuine opponent-adjusted home/road asymmetry IS captured."""
    # Part 1: All-neutral history -> exact 0 HCA and symmetric matchup.
    neutral_games: list[Game] = []
    teams = ["Alpha", "Beta", "Gamma", "Delta"]
    idx = 0
    for day in range(12):
        for i in range(0, 4, 2):
            h, a = teams[(i + day) % 4], teams[(i + 1 + day) % 4]
            neutral_games.append(
                _make_game(
                    f"n{idx}",
                    h,
                    a,
                    START + timedelta(days=day),
                    home_score=80.0,
                    away_score=74.0,
                    neutral=True,
                )
            )
            idx += 1
    srs_cfg = ForecastConfig(opponent_adjusted_ratings=True, venue_split_ratings=True)
    model = HistoryModel(srs_cfg)
    probe_ab = _make_game("p_ab", "Alpha", "Beta", START + timedelta(days=20), neutral=True)
    probe_ba = _make_game("p_ba", "Beta", "Alpha", START + timedelta(days=20), neutral=True)
    b_ab = model.baseline(probe_ab, neutral_games, Period.FULL_GAME)
    b_ba = model.baseline(probe_ba, neutral_games, Period.FULL_GAME)
    assert b_ab is not None and b_ba is not None
    assert b_ab.margin == pytest.approx(-b_ba.margin, abs=1e-9)

    # Part 2: Altitude team ("Denver") truly plays +8 stronger at home and -8
    # weaker on the road vs identical-strength opponents ("Flat" is flat +/-2).
    # Use symmetric timestamps per round so home/away time weights are identical.
    venue_games: list[Game] = []
    v_idx = 0
    for rnd in range(6):
        ts = START + timedelta(days=rnd * 4)
        for opp in ("Opp1", "Opp2", "Opp3", "Opp4"):
            venue_games.append(
                _make_game(f"v{v_idx}", "Denver", opp, ts, home_score=84.0, away_score=76.0)
            )
            v_idx += 1
            venue_games.append(
                _make_game(f"v{v_idx}", opp, "Denver", ts, home_score=84.0, away_score=76.0)
            )
            v_idx += 1
            venue_games.append(
                _make_game(f"v{v_idx}", "Flat", opp, ts, home_score=81.0, away_score=79.0)
            )
            v_idx += 1
            venue_games.append(
                _make_game(f"v{v_idx}", opp, "Flat", ts, home_score=81.0, away_score=79.0)
            )
            v_idx += 1
    venue_games.sort(key=lambda g: g.scheduled_utc)

    t_den_home = _make_game("dh", "Denver", "Opp1", START + timedelta(days=40))
    t_flat_home = _make_game("fh", "Flat", "Opp1", START + timedelta(days=40))
    flat_model = HistoryModel(
        ForecastConfig(opponent_adjusted_ratings=True, venue_split_ratings=False)
    )
    split_model = HistoryModel(
        ForecastConfig(opponent_adjusted_ratings=True, venue_split_ratings=True)
    )
    b_flat_dh = flat_model.baseline(t_den_home, venue_games, Period.FULL_GAME)
    b_flat_fh = flat_model.baseline(t_flat_home, venue_games, Period.FULL_GAME)
    b_split_dh = split_model.baseline(t_den_home, venue_games, Period.FULL_GAME)
    b_split_fh = split_model.baseline(t_flat_home, venue_games, Period.FULL_GAME)
    assert b_flat_dh is not None and b_flat_fh is not None
    assert b_split_dh is not None and b_split_fh is not None
    # Both Denver and Flat have 0 overall net rating, so macro-HCA predicts equal
    # home edges against Opp1, whereas venue-split SRS gives altitude-boosted
    # Denver a substantially stronger home margin than Flat.
    assert b_flat_dh.margin == pytest.approx(b_flat_fh.margin, abs=1e-6)
    assert b_split_dh.margin > b_split_fh.margin + 2.0

    # Part 3: Cupcakes-at-home SOS contamination test.
    # "HomeCupcakes" plays weak opponents at home (+20 margins) and elite opponents
    # on the road (-20 margins), with TRUE HCA = +3.0 everywhere (zero extra venue split).
    # Opponent-adjusted venue-split SRS must NOT hallucinate a giant home/road split,
    # whereas unadjusted raw venue-split hallucinates a massive fake home bias.
    cupcake_games: list[Game] = []
    strength = {
        "HomeCupcakes": 0.0,
        "Balanced": 0.0,
        "Elite1": 20.0,
        "Elite2": 20.0,
        "Weak1": -20.0,
        "Weak2": -20.0,
    }
    c_idx = 0
    for rnd in range(6):
        ts = START + timedelta(days=rnd * 3)
        # HomeCupcakes hosts Weak1/Weak2 and visits Elite1/Elite2 (pure SOS skew, HCA=3)
        for opp in ("Weak1", "Weak2"):
            m = strength["HomeCupcakes"] - strength[opp] + 3.0
            cupcake_games.append(
                _make_game(
                    f"c{c_idx}", "HomeCupcakes", opp, ts, home_score=75 + m / 2, away_score=75 - m / 2
                )
            )
            c_idx += 1
        for opp in ("Elite1", "Elite2"):
            m = strength[opp] - strength["HomeCupcakes"] + 3.0
            cupcake_games.append(
                _make_game(
                    f"c{c_idx}", opp, "HomeCupcakes", ts, home_score=75 + m / 2, away_score=75 - m / 2
                )
            )
            c_idx += 1
        # Balanced plays everyone symmetrically at home and away, and Elite plays Weak.
        for opp in ("Elite1", "Weak1"):
            m1 = strength["Balanced"] - strength[opp] + 3.0
            cupcake_games.append(
                _make_game(
                    f"c{c_idx}", "Balanced", opp, ts, home_score=75 + m1 / 2, away_score=75 - m1 / 2
                )
            )
            c_idx += 1
            m2 = strength[opp] - strength["Balanced"] + 3.0
            cupcake_games.append(
                _make_game(
                    f"c{c_idx}", opp, "Balanced", ts, home_score=75 + m2 / 2, away_score=75 - m2 / 2
                )
            )
            c_idx += 1
        m_ew = strength["Elite2"] - strength["Weak2"] + 3.0
        cupcake_games.append(
            _make_game(
                f"c{c_idx}", "Elite2", "Weak2", ts, home_score=75 + m_ew / 2, away_score=75 - m_ew / 2
            )
        )
        c_idx += 1
        m_we = strength["Weak2"] - strength["Elite2"] + 3.0
        cupcake_games.append(
            _make_game(
                f"c{c_idx}", "Weak2", "Elite2", ts, home_score=75 + m_we / 2, away_score=75 - m_we / 2
            )
        )
        c_idx += 1

    t_hc_home = _make_game("hch", "HomeCupcakes", "Balanced", START + timedelta(days=30))
    raw_split_model = HistoryModel(
        ForecastConfig(opponent_adjusted_ratings=False, venue_split_ratings=True)
    )
    srs_split_model = HistoryModel(
        ForecastConfig(opponent_adjusted_ratings=True, venue_split_ratings=True)
    )
    raw_hc = raw_split_model.baseline(t_hc_home, cupcake_games, Period.FULL_GAME)
    srs_hc = srs_split_model.baseline(t_hc_home, cupcake_games, Period.FULL_GAME)
    assert raw_hc is not None and srs_hc is not None
    # True margin is +3.0 (equal-strength teams, pure +3.0 HCA). Raw venue-split
    # mistakes cupcakes-at-home for >+8 pts of fake home edge, whereas opponent-
    # adjusted venue-split SRS stays close to the true +3.0 HCA.
    assert raw_hc.margin > 10.0
    assert abs(srs_hc.margin - 3.0) < 2.0
    assert abs(srs_hc.margin - 3.0) < abs(raw_hc.margin - 3.0) - 5.0


def test_opponent_adjusted_time_decay_and_long_span_anchor_rebase():
    """Recent games dominate stale older games, and century-spanning timestamps
    rebase cleanly without float overflow while preserving indexed parity."""
    games: list[Game] = []
    # Old era (100 years earlier): Team A dominates Team B by +20.
    ancient_start = datetime(1926, 11, 1, 20, tzinfo=UTC)
    for k in range(15):
        games.append(
            _make_game(
                f"old_{k}",
                "Team A" if k % 2 == 0 else "Team B",
                "Team B" if k % 2 == 0 else "Team A",
                ancient_start + timedelta(days=k),
                home_score=90.0 if k % 2 == 0 else 70.0,
                away_score=70.0 if k % 2 == 0 else 90.0,
                neutral=True,
            )
        )
    # Current era (100 years later, > 200 * half_life_days): Team B dominates Team A by +20.
    for k in range(15):
        games.append(
            _make_game(
                f"new_{k}",
                "Team A" if k % 2 == 0 else "Team B",
                "Team B" if k % 2 == 0 else "Team A",
                START + timedelta(days=k),
                home_score=70.0 if k % 2 == 0 else 90.0,
                away_score=90.0 if k % 2 == 0 else 70.0,
                neutral=True,
            )
        )
    target = _make_game("t_now", "Team A", "Team B", START + timedelta(days=20), neutral=True)
    cfg = ForecastConfig(
        opponent_adjusted_ratings=True,
        srs_half_life_days=90.0,
        venue_split_ratings=True,
    )
    model = HistoryModel(cfg)
    index = _IndexedHistory(games, cfg.recent_half_life_games)
    b_idx = model.baseline(target, _HistoryView(index, 0, len(games)), Period.FULL_GAME)
    b_raw = model.baseline(target, games, Period.FULL_GAME)
    assert b_idx is not None and b_raw is not None
    assert math.isfinite(b_idx.home) and math.isfinite(b_idx.away)
    # Team B strongly favored now (Team A margin strongly negative).
    assert b_idx.margin < -10.0
    assert b_idx.home == pytest.approx(b_raw.home, abs=1e-8)
    assert b_idx.away == pytest.approx(b_raw.away, abs=1e-8)


def test_opponent_adjusted_edge_cases_and_config_validation():
    """Disconnected pods, unseen teams, self-play, missing period scores,
    config validation, and signature isolation all behave cleanly."""
    with pytest.raises(ValueError, match="SRS shrinkage prior and half-life"):
        ForecastConfig(srs_prior_games=0.0)
    with pytest.raises(ValueError, match="SRS shrinkage prior and half-life"):
        ForecastConfig(srs_half_life_days=-10.0)

    # Disconnected pods (Pod 1: A/B, Pod 2: C/D) + 1 self-play + 1 missing actual.
    games: list[Game] = []
    for k in range(12):
        games.append(
            _make_game(
                f"p1_{k}",
                "Pod1_A",
                "Pod1_B",
                START + timedelta(days=k),
                home_score=85.0,
                away_score=75.0,
            )
        )
        games.append(
            _make_game(
                f"p2_{k}",
                "Pod2_C",
                "Pod2_D",
                START + timedelta(days=k, hours=2),
                home_score=78.0,
                away_score=72.0,
            )
        )
    games.append(
        _make_game(
            "self_play",
            "Pod1_A",
            "Pod1_A",
            START + timedelta(days=13),
            home_score=80.0,
            away_score=76.0,
        )
    )
    games.append(
        _make_game("missing_actual", "Pod1_A", "Pod2_C", START + timedelta(days=14))
    )
    games.sort(key=lambda g: g.scheduled_utc)

    cfg = ForecastConfig(opponent_adjusted_ratings=True, venue_split_ratings=True)
    model = HistoryModel(cfg)
    index = _IndexedHistory(games, cfg.recent_half_life_games)
    view = _HistoryView(index, 0, len(games))

    # Cross-pod matchup and unseen expansion team converge with finite outputs.
    cross = _make_game("cross", "Pod1_A", "Pod2_D", START + timedelta(days=20))
    unseen = _make_game("unseen", "Expansion U", "Pod1_B", START + timedelta(days=20))
    b_cross_idx = model.baseline(cross, view, Period.FULL_GAME)
    b_cross_raw = model.baseline(cross, games, Period.FULL_GAME)
    b_unseen = model.baseline(unseen, view, Period.FULL_GAME)
    assert b_cross_idx is not None and b_cross_raw is not None and b_unseen is not None
    assert math.isfinite(b_cross_idx.margin)
    assert b_cross_idx.home == pytest.approx(b_cross_raw.home, abs=1e-8)
    assert b_cross_idx.away == pytest.approx(b_cross_raw.away, abs=1e-8)
    assert b_unseen.home_team_effective_games == 0.0
    assert b_unseen.away_team_effective_games > 0.0

    # Different SRS priors on the same _IndexedHistory must not cross-contaminate
    # cached residual streams.
    m_low = HistoryModel(
        ForecastConfig(opponent_adjusted_ratings=True, srs_prior_games=1.0)
    )
    m_high = HistoryModel(
        ForecastConfig(opponent_adjusted_ratings=True, srs_prior_games=10.0)
    )
    assert m_low._baseline_config_signature() != m_high._baseline_config_signature()
    r_low = m_low._residual_samples(view, Period.FULL_GAME)
    r_high = m_high._residual_samples(view, Period.FULL_GAME)
    assert r_low and r_high
    assert r_low != r_high


def test_opponent_adjusted_preserves_game_count_effective_games_across_offseason():
    """Offseason calendar-day decay in SRS must not drop team_history effective_games
    below team_prior_games (8.0) and starve the calibration pool."""
    prior_season_start = START - timedelta(days=280)
    games: list[Game] = []
    # 20 prior-season games for Home_A and Away_B ~250 days ago, plus 4 current games.
    for i in range(20):
        games.append(
            _make_game(
                f"prior_h_{i}",
                "Home_A" if i % 2 == 0 else "Peer_1",
                "Peer_1" if i % 2 == 0 else "Home_A",
                prior_season_start + timedelta(days=i * 2),
                home_score=80.0,
                away_score=74.0,
            )
        )
        games.append(
            _make_game(
                f"prior_a_{i}",
                "Away_B" if i % 2 == 0 else "Peer_2",
                "Peer_2" if i % 2 == 0 else "Away_B",
                prior_season_start + timedelta(days=i * 2 + 1),
                home_score=75.0,
                away_score=72.0,
            )
        )
    for i in range(4):
        games.append(
            _make_game(
                f"curr_h_{i}",
                "Home_A",
                "Peer_1",
                START + timedelta(days=i * 3),
                home_score=82.0,
                away_score=75.0,
            )
        )
        games.append(
            _make_game(
                f"curr_a_{i}",
                "Away_B",
                "Peer_2",
                START + timedelta(days=i * 3 + 1),
                home_score=77.0,
                away_score=73.0,
            )
        )
    games.sort(key=lambda g: g.scheduled_utc)

    cfg = league_forecast_config(League.NCAA_M)
    model = HistoryModel(cfg)
    index = _IndexedHistory(games, cfg.recent_half_life_games)
    view = _HistoryView(index, 0, len(games))
    target = _make_game("curr_matchup", "Home_A", "Away_B", START + timedelta(days=20))

    b_idx = model.baseline(target, view, Period.FULL_GAME)
    b_raw = model.baseline(target, games, Period.FULL_GAME)
    assert b_idx is not None and b_raw is not None
    assert b_idx.home_team_effective_games == pytest.approx(b_raw.home_team_effective_games, abs=1e-9)
    assert b_idx.away_team_effective_games == pytest.approx(b_raw.away_team_effective_games, abs=1e-9)
    # 24 games with recent_half_life_games=20.0 -> ~16.2 effective games >= 8.0,
    # even though 20 of those games happened ~260 days earlier.
    assert b_idx.home_team_effective_games >= cfg.team_prior_games
    assert b_idx.away_team_effective_games >= cfg.team_prior_games
    th = model._team_history([b_idx])
    assert th is not None and th["sufficient_for_accas"] is True

