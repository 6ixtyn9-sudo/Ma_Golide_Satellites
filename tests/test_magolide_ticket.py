"""Magolide Auto Ticket: the dynamic bar, the placement rule, the controller, the lock."""
import json

import pytest

from scripts.magolide_ticket import (
    Rule, compose, controller_multiplier, leg_profit, load_pool, render, settle, walk_forward,
)

CARD = """# picks
  [m] Home A vs Away A · KO 2026-12-01 01:00 SAST
      SPREAD full_game -3.5 -> HOME · p=60.0% (raw 60.0%) @1.95 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
      MONEYLINE full_game -> HOME · p=80.0% (raw 80.0%) @1.50 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED
  [m] Home B vs Away B · KO 2026-12-01 03:00 SAST
      TOTAL full_game 150.5 -> OVER · p=60.0% (raw 60.0%) @1.95 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED
  [m] Home C vs Away C · KO 2026-12-02 01:00 SAST
      MONEYLINE full_game -> HOME · p=70.0% (raw 70.0%) @1.60 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
"""


def _row(market, selection, line, p, price, bucket="ELIGIBLE_CLEAN", n=100, home="Home A", away="Away A"):
    return {
        "home": home, "away": away, "market": market, "period": "full_game",
        "selection": selection, "line": line, "raw_probability": p, "calibrated_probability": p,
        "model": "team_history_empirical", "bucket": bucket,
        "calibration": {"n": n, "status": "calibrated", "sufficient_for_accas": True},
        "book": {"book": "DraftKings", "selected_decimal_price": price,
                 "side_prices": {"home": price, "away": 1.95, "over": price, "under": 1.95}},
    }


def test_rule_bar_scales_with_evidence_and_controller():
    rule = Rule()
    thin, thick = {"n": 25}, {"n": 900}
    assert rule.bar(thin, 1.0) == pytest.approx(2.0 + 10.0 / 5)
    assert rule.bar(thick, 1.0) == pytest.approx(2.0 + 10.0 / 30)
    assert rule.bar(thin, 1.5) == pytest.approx(1.5 * rule.bar(thin, 1.0))
    assert controller_multiplier([1.0] * 29, rule) == 1.0          # too few legs: feedback off
    assert controller_multiplier([-1.0] * 50, rule) == pytest.approx(rule.a_max)
    assert controller_multiplier([1.0] * 50, rule) == pytest.approx(rule.a_min)
    assert controller_multiplier([-1.0, 1.0] * 25, rule) == pytest.approx(1.0)  # break-even: neutral


def test_compose_ranks_by_edge_and_enforces_odds_cap_and_timing():
    rule = Rule(max_legs=5, max_combined=5.0)
    legs = [
        {"edge": 9.0, "n": 100, "price": 1.95, "cutoff": "2026-12-01T21:00:00Z", "tip": "2026-12-01T23:00:00Z"},
        {"edge": 8.0, "n": 100, "price": 1.95, "cutoff": "2026-12-01T21:30:00Z", "tip": "2026-12-01T23:30:00Z"},
        {"edge": 7.0, "n": 100, "price": 1.95, "cutoff": "2026-12-01T22:00:00Z", "tip": "2026-12-01T20:00:00Z"},  # too late
        {"edge": 1.0, "n": 100, "price": 3.00, "cutoff": "2026-12-01T21:00:00Z", "tip": "2026-12-01T23:00:00Z"},  # below bar
        {"edge": 6.5, "n": 100, "price": 9.00, "cutoff": "2026-12-01T21:00:00Z", "tip": "2026-12-01T23:00:00Z"},  # odds cap
    ]
    chosen, combined, skipped = compose(legs, 1.0, rule)
    assert [leg["edge"] for leg in chosen] == [9.0, 8.0]
    assert combined == pytest.approx(1.95 * 1.95)
    assert sorted(leg["edge"] for leg in skipped) == [6.5, 7.0]


def test_walk_forward_settles_and_locks_the_controller(tmp_path, monkeypatch, capsys):
    localdata = tmp_path / "localdata"
    league = localdata / "test_league"
    league.mkdir(parents=True)
    (league / "picks_2026-12-01.txt").write_text(CARD, encoding="utf-8")
    (league / "picks_2026-12-02.txt").write_text(CARD, encoding="utf-8")
    def g(tip, cut, rows):
        return {"scheduled_utc": tip, "decision_cutoff_utc": cut, "rows": rows}
    state = {"frozen_by_date": {
        "2026-12-01": {
            # 80% @1.50 claims +20% value: implausible, never in the pool.
            "g0": g("2026-12-01T22:00:00Z", "2026-12-01T20:00:00Z", [_row("moneyline", "home", None, 0.80, 1.50)]),
            # 58% @1.95: +13% value, +8pp over the devigged 50/50 quote. Card: spread HOME WON.
            "g1": g("2026-12-01T23:00:00Z", "2026-12-01T21:00:00Z", [_row("spread", "home", -3.5, 0.58, 1.95)]),
            # 72% @1.30 vs a 1.95 opposite: +12pp over the devigged 60%. Card: moneyline HOME LOST.
            "g2": g("2026-12-01T23:30:00Z", "2026-12-01T21:30:00Z", [_row("moneyline", "home", None, 0.72, 1.30)]),
        },
        "2026-12-02": {"g3": g("2026-12-02T23:00:00Z", "2026-12-02T21:00:00Z",
                               [_row("moneyline", "home", None, 0.70, 1.60, home="Home C", away="Away C")])},
    }}
    (league / "pick_lifecycle_state.json").write_text(json.dumps(state), encoding="utf-8")
    from scripts.clv_gate_report import card_grades

    rule = Rule(feedback_min=2, window=50)
    pool, implausible = load_pool(localdata, card_grades(localdata), probability="calibrated", rule=rule)
    assert implausible == 1  # the 80% @1.50 leg claims +20% EV
    assert set(pool) == {"2026-12-01", "2026-12-02"}
    record = walk_forward(pool, rule)
    first, second = record
    assert first["a"] == 1.0                                      # nothing settled yet
    assert [leg["market"] for leg in first["legs"]] == ["moneyline", "spread"]  # by edge, g0 excluded
    assert first["combined"] == pytest.approx(1.30 * 1.95)
    assert first["profit"] == -1.0                                # the moneyline leg lost
    assert second["legs"] == [] and second["cleared"] == 1         # lone leg: no acca
    # 2 legs settled >= feedback_min: recent leg ROI = (0.95 - 1.0) / 2 -> a = 1 + 2 * 0.025
    assert second["a"] == pytest.approx(1.05)
    # Settlement: a loss anywhere settles the acca at -1; an ungraded leg with no loss keeps it pending.
    assert settle([{"grade": 1.0, "price": 1.5}, {"grade": 0.0, "price": 1.5}], 2.25) == -1.0
    assert settle([{"grade": 1.0, "price": 1.5}, {"grade": None, "price": 1.5}], 2.25) is None
    assert settle([{"grade": 1.0, "price": 1.5}], 1.5) == pytest.approx(0.5)
    assert leg_profit({"grade": None, "price": 1.5}) is None and leg_profit({"grade": 1.0, "price": 1.5}) == pytest.approx(0.5)

    card = render(record, rule, probability="calibrated", implausible=implausible)
    assert "PAPER ACCA — 1 legs" not in card
    assert "NO PAPER BET — 1 of 1 eligible leg(s) cleared the bar; an acca needs 2." in card
    assert "RESULT — LOST -1.000u" not in card  # the rendered date (12-02) is a no-bet, not the lost acca
    assert "RECORD · 1 ticket(s) settled: 0 won / 1 lost" in card
    assert "bar = a × (2.0 + 10.0/√n)" in card

    # CLI: write guard, then write-once lock.
    monkeypatch.setattr("sys.argv", ["magolide_ticket.py", "--localdata", str(localdata), "--feedback-min", "2"])
    monkeypatch.delenv("ALLOW_MAGOLIDE_WRITES", raising=False)
    import scripts.magolide_ticket as m
    monkeypatch.setattr("sys.argv", ["magolide_ticket.py", "--localdata", str(localdata), "--write"])
    with pytest.raises(SystemExit):
        m.main()
    capsys.readouterr()
    monkeypatch.setenv("ALLOW_MAGOLIDE_WRITES", "true")
    m.main()
    assert "wrote" in capsys.readouterr().out
    target = localdata / "magolide" / "auto_ticket_2026-12-02.txt"
    locked = target.read_text(encoding="utf-8")
    m.main()
    assert "locked:" in capsys.readouterr().out and target.read_text(encoding="utf-8") == locked
