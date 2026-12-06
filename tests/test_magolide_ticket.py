"""Magolide Auto Ticket: the evidence detector, the placement rule, the controller, the lock."""
import json

import pytest

from scripts.magolide_ticket import (
    Rule, adjusted_value, cell_stats, compose, controller_multiplier, leg_profit, load_pool, render, settle,
    walk_forward,
)

CARD = """# picks
  [m] Home A vs Away A · KO 2026-12-01 01:00 SAST
      SPREAD full_game -3.5 -> HOME · p=58.0% (raw 58.0%) @1.95 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
      MONEYLINE full_game -> HOME · p=80.0% (raw 80.0%) @1.50 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED
  [m] Home B vs Away B · KO 2026-12-01 03:00 SAST
      MONEYLINE full_game -> HOME · p=72.0% (raw 72.0%) @1.30 DraftKings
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


def _legs(n, win_rate, p_market=0.5, league="L", market="m"):
    """n graded legs of one cell with the given hit rate: the raw material of a class edge."""
    wins = round(win_rate * n)
    return [{"league": league, "market": market, "p_market": p_market, "edge": 3.0,
             "grade": 1.0 if i < wins else 0.0} for i in range(n)]


def test_cell_stats_believes_only_what_survives_its_own_error():
    rule = Rule()
    # Five identical winners are not +40pp of edge: too few legs, no read at all.
    tiny = cell_stats(_legs(5, 1.0), rule.edge_prior_sd)[("L", "m")]
    assert tiny.class_edge_pp == 0.0 and tiny.raw_class_edge_pp == pytest.approx(50.0)
    # A real +6pp edge over 400 legs: raw ~+6, binomial error ~2.5pp, believed ~4.3pp, decided.
    real = cell_stats(_legs(400, 0.56), rule.edge_prior_sd)[("L", "m")]
    assert real.raw_class_edge_pp == pytest.approx(6.0, abs=0.3)
    assert real.raw_class_edge_se == pytest.approx(2.5, abs=0.1)
    assert real.class_edge_pp == pytest.approx(6.0 * 16 / (16 + 6.25), abs=0.4)
    assert real.lower_bound_pp > 0 and real.legs_to_verdict == 0
    # The same edge over 100 legs is believed at ~2.3pp and is not decided.
    thin = cell_stats(_legs(100, 0.56), rule.edge_prior_sd)[("L", "m")]
    assert thin.class_edge_pp == pytest.approx(2.3, abs=0.2)
    assert thin.lower_bound_pp < 0 and thin.legs_to_verdict > 0
    # No edge: believed ~0; a negative edge has no verdict to wait for.
    assert abs(cell_stats(_legs(400, 0.50), rule.edge_prior_sd)[("L", "m")].class_edge_pp) < 0.5
    assert cell_stats(_legs(400, 0.46), rule.edge_prior_sd)[("L", "m")].legs_to_verdict is None
    assert cell_stats([], rule.edge_prior_sd) == {}


def test_a_leg_is_priced_by_its_cells_believed_edge_not_its_claim():
    rule = Rule()
    leg = {"p_market": 0.5, "price": 1.91, "edge": 12.0}  # a big claim
    p_adj, ev = adjusted_value(leg, None)
    assert (p_adj, ev) == pytest.approx((0.5, 0.5 * 1.91 - 1.0))  # no cell read: market minus hold
    stat = cell_stats(_legs(400, 0.56), rule.edge_prior_sd)[("L", "m")]
    p_adj, ev = adjusted_value(leg, stat)
    assert p_adj == pytest.approx(0.5 + stat.class_edge_pp / 100.0)  # the claim itself adds nothing
    assert ev > rule.min_ev
    # A cell with no read still prices a leg at the market; its claim is ignored.
    assert adjusted_value({**leg, "edge": 30.0}, cell_stats(_legs(5, 1.0), rule.edge_prior_sd)[("L", "m")])[1] < 0


def _leg(league, game, edge, price, cutoff, tip, p_market=0.5):
    return {"league": league, "game": game, "market": "m", "price": price, "p_market": p_market, "edge": edge,
            "cutoff": cutoff, "tip": tip, "grade": None, "home": "H", "away": "A", "selection": "home",
            "line": None, "book": "B", "p": p_market + edge / 100.0, "n": 100}


def test_compose_ranks_by_value_one_per_game_and_enforces_caps_and_timing():
    rule = Rule(max_legs=5, max_combined=5.0)
    stats = {("X", "m"): cell_stats(_legs(400, 0.56), rule.edge_prior_sd)[("L", "m")]}  # X has a real edge
    legs = [
        _leg("X", "g1", 9.0, 1.91, "2026-12-01T21:00:00Z", "2026-12-01T23:00:00Z"),
        _leg("X", "g1", 2.0, 1.91, "2026-12-01T21:00:00Z", "2026-12-01T23:00:00Z"),   # same game, smaller claim
        _leg("X", "g2", 3.0, 1.91, "2026-12-01T21:30:00Z", "2026-12-01T23:30:00Z"),
        _leg("X", "g3", 3.0, 1.91, "2026-12-01T22:00:00Z", "2026-12-01T20:00:00Z"),   # frozen after g1 tips
        _leg("X", "g4", 3.0, 9.00, "2026-12-01T21:00:00Z", "2026-12-01T23:00:00Z"),   # combined odds cap
        _leg("Y", "g5", 12.0, 1.91, "2026-12-01T21:00:00Z", "2026-12-01T23:00:00Z"),  # no read: market minus hold
    ]
    chosen, combined, positive = compose(legs, stats, 1.0, rule)
    assert [leg["game"] for leg in chosen] == ["g1", "g2"]
    # The size of the claim changes nothing: both g1 legs carry the same adjusted
    # probability, which is the cell's believed edge over the market.
    assert legs[0]["p_adj"] == legs[1]["p_adj"] == pytest.approx(0.5 + stats[("X", "m")].class_edge_pp / 100.0)
    assert combined == pytest.approx(1.91 * 1.91)
    assert all(leg["league"] == "X" for leg in positive)


def test_walk_forward_fires_on_decided_evidence_and_never_before(tmp_path, monkeypatch, capsys):
    localdata = tmp_path / "localdata"
    league = localdata / "test_league"
    league.mkdir(parents=True)
    (league / "picks_2026-12-01.txt").write_text(CARD, encoding="utf-8")
    (league / "picks_2026-12-02.txt").write_text(CARD, encoding="utf-8")

    def g(tip, cut, rows):
        return {"scheduled_utc": tip, "decision_cutoff_utc": cut, "rows": rows}

    state = {"frozen_by_date": {
        # 80% @1.50 claims +20% value: implausible, never in the pool.
        "2026-12-01": {
            "g0": g("2026-12-01T22:00:00Z", "2026-12-01T20:00:00Z", [_row("moneyline", "home", None, 0.80, 1.50)]),
            # 58% @1.95: +13% value, +8pp claimed. Card: spread HOME WON. Home B: moneyline LOST.
            "g1": g("2026-12-01T23:00:00Z", "2026-12-01T21:00:00Z", [_row("spread", "home", -3.5, 0.58, 1.95)]),
            "g2": g("2026-12-01T23:30:00Z", "2026-12-01T21:30:00Z",
                    [_row("moneyline", "home", None, 0.72, 1.30, home="Home B", away="Away B")]),
        },
        "2026-12-02": {"g3": g("2026-12-02T23:00:00Z", "2026-12-02T21:00:00Z",
                               [_row("moneyline", "home", None, 0.70, 1.60, home="Home C", away="Away C")])},
    }}
    (league / "pick_lifecycle_state.json").write_text(json.dumps(state), encoding="utf-8")
    from scripts.clv_gate_report import card_grades

    grades = card_grades(localdata)
    # Default prior: one day of history cannot make a cell believed, so no ticket on day 2.
    rule = Rule(feedback_min=2)
    pool, implausible = load_pool(localdata, grades, probability="calibrated", rule=rule)
    assert implausible == 1 and set(pool) == {"2026-12-01", "2026-12-02"}
    record = walk_forward(pool, rule)
    assert [len(r["legs"]) for r in record] == [0, 0]
    assert record[1]["stats"][("test_league", "moneyline")].n == 1  # only earlier dates feed the read

    # Fewer than ten graded legs is no read at all, whatever the prior says.
    open_rule = Rule(feedback_min=1, edge_prior_sd=1000.0)
    pool_open, _ = load_pool(localdata, grades, probability="calibrated", rule=open_rule)
    assert walk_forward(pool_open, open_rule)[1]["legs"] == []
    assert walk_forward(pool_open, open_rule)[1]["stats"][("test_league", "moneyline")].class_edge_pp == 0.0

    # Wiring from cell read -> value -> ticket -> controller -> settlement, on a
    # synthetic cell: day 1 settles 12 legs (10 won, p_market 50%); day 2 offers
    # two legs of that cell. Under the default prior the read is ~+2.4pp and the
    # value bar is not cleared; with the prior opened wide it is, the acca wins,
    # and the controller reacts to the settled legs.
    def dated(date, games, wins):
        legs = []
        for index in range(games):
            legs.append({"league": "L", "market": "m", "game": f"{date}-g{index}", "date": date, "p_market": 0.5,
                         "edge": 3.0, "p": 0.53, "price": 1.91, "n": 100, "home": "H", "away": "A", "selection": "home",
                         "line": None, "book": "B", "cutoff": f"{date}T21:00:00Z", "tip": f"{date}T23:00:00Z",
                         "grade": (1.0 if index < wins else 0.0) if games != 2 else 1.0})
        return legs
    synthetic = {"2026-12-01": dated("2026-12-01", 12, 10), "2026-12-02": dated("2026-12-02", 2, 2)}
    quiet = walk_forward(synthetic, Rule())
    assert [len(r["legs"]) for r in quiet] == [0, 0]
    assert quiet[1]["stats"][("L", "m")].class_edge_pp == pytest.approx(100 * (10 / 12 - 0.5) * 16 / (16 + 100 ** 2 * 0.25 / 12), abs=0.05)
    fired = walk_forward(synthetic, Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert fired[0]["legs"] == [] and fired[0]["a"] == 1.0
    assert [leg["game"] for leg in fired[1]["legs"]] == ["2026-12-02-g0", "2026-12-02-g1"]
    assert fired[1]["combined"] == pytest.approx(1.91 * 1.91)
    assert fired[1]["profit"] == pytest.approx(1.91 * 1.91 - 1.0)  # both won
    assert fired[1]["a"] == 1.0
    record = fired
    chosen = fired[1]["legs"]
    combined = fired[1]["combined"]
    assert settle([chosen[0], {**chosen[1], "grade": 0.0}], combined) == -1.0   # a loss settles at -1
    assert settle([chosen[0], {**chosen[1], "grade": None}], combined) is None  # undecided stays open
    assert leg_profit({"grade": None, "price": 1.5}) is None and leg_profit({"grade": 1.0, "price": 1.5}) == pytest.approx(0.5)
    # A third date inherits the controller: two winning legs -> a at its floor.
    third = walk_forward({**synthetic, "2026-12-03": dated("2026-12-03", 2, 2)}, Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert third[2]["a"] == pytest.approx(Rule().a_min)

    # Controller: silent until feedback_min legs, then up after losses, down after wins, clipped, neutral at break-even.
    rule = Rule(feedback_min=2)
    assert controller_multiplier([-1.0], rule) == 1.0
    assert controller_multiplier([-1.0, -1.0], rule) == pytest.approx(1.5)
    assert controller_multiplier([1.0] * 50, rule) == pytest.approx(rule.a_min)
    assert controller_multiplier([-1.0, 1.0] * 25, rule) == pytest.approx(1.0)

    # Card and CLI: write guard, then write-once lock.
    card = render(record, Rule(feedback_min=1, edge_prior_sd=1000.0))
    lines = card.splitlines()
    assert lines[3] == "PAPER BET · 2 legs @ 3.648 · 1.000u" and lines[4] == ""
    assert lines[5] == "  L       H vs A  M HOME              @1.910  B" and lines[6] == lines[5]  # one per game: g0 and g1
    assert lines[7] == "" and lines[8] == "  RESULT   WON +2.648u"
    assert lines[10] == "CLOSEST TO PROVING AN EDGE"
    assert lines[11].startswith("  L / m ") and " 12 legs   hit 83.3% vs market 50.0% " in lines[11] and lines[11].endswith("proven")
    assert "RECORD   2 days · 1 bet: 1 won, 0 lost, 0 open · 2 legs · bank 102.648u" in lines
    assert sum(1 for ln in lines if ln.startswith("RULE")) == 1 and len(lines) == 18  # one screen, no table
    assert not any(("pp" in ln or "a = " in ln and "clip" in ln) for ln in lines), "no formulas on the card"
    quiet_card = render(quiet, Rule())
    assert quiet_card.splitlines()[3] == "NO BET · 0 of 2 eligible leg(s) clear the 2.0% bar"
    # Day 2: the cell's lower bound is above zero, yet shrinkage leaves too little to bet on.
    assert "An edge is proven, but no leg today is priced high enough to clear the bar." in quiet_card
    # Day 1: nothing to learn from yet.
    first = render(quiet[:1], Rule())
    assert "No settled legs to learn from yet." in first and "CLOSEST" not in first and "1 day ·" in first
    # A cell sitting exactly on the market: nothing proven.
    flat = {("L", "m"): cell_stats(_legs(400, 0.50), Rule().edge_prior_sd)[("L", "m")]}
    flat_card = render([{**quiet[1], "stats": flat}], Rule())
    assert "No league and market has proven an edge over the market yet." in flat_card
    assert "none yet: no league/market with 10+ settled legs is beating the market" in flat_card
    # A pending bet says so.
    pending = render([{**record[1], "profit": None}], Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert "  RESULT   pending" in pending.splitlines() and "1 open" in pending
    import scripts.magolide_ticket as m
    monkeypatch.delenv("ALLOW_MAGOLIDE_WRITES", raising=False)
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
