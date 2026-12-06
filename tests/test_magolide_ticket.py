"""Magolide Auto Ticket: the evidence detector, the three cards, the controller, the lock."""
import json

import pytest

from scripts.magolide_ticket import (
    CARDS, Rule, adjusted_value, cell_stats, compose, controller_multiplier, leg_profit, load_pool, render, settle,
    walk_forward,
)

SPEC = {card.key: card for card in CARDS}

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


def _legs(n, win_rate, p_market=0.5, league="L", market="m", per_game=1):
    """n graded legs of one cell with the given hit rate: the raw material of a class edge.

    ``per_game`` legs share a game, so the cell's error is counted on n / per_game games.
    """
    wins = round(win_rate * n)
    return [{"league": league, "market": market, "p_market": p_market, "edge": 3.0, "game": f"g{i // per_game}",
             "grade": 1.0 if i < wins else 0.0} for i in range(n)]


def _leg(league, game, edge, price, cutoff, tip, p_market=0.5):
    return {"league": league, "game": game, "market": "m", "price": price, "p_market": p_market, "edge": edge,
            "cutoff": cutoff, "tip": tip, "grade": None, "home": "H", "away": "A", "selection": "home",
            "line": None, "book": "B", "p": p_market + edge / 100.0, "n": 100}


def test_cell_stats_believes_only_what_survives_its_own_error():
    rule = Rule()
    # Five identical winners are not +40pp of edge: too few legs, no read at all.
    tiny = cell_stats(_legs(5, 1.0), rule.edge_prior_sd)[("L", "m")]
    assert tiny.class_edge_pp == 0.0 and tiny.raw_class_edge_pp == pytest.approx(50.0)
    # A +6pp edge over 400 legs in 400 games: raw ~+6, binomial error ~2.5pp, believed ~4.3pp.
    # z = 2.4 is short of the 3 the look policy demands ((3 × 50 / 6)² = 625 games), so ~225 to go.
    real = cell_stats(_legs(400, 0.56), rule.edge_prior_sd)[("L", "m")]
    assert real.raw_class_edge_pp == pytest.approx(6.0, abs=0.3)
    assert real.raw_class_edge_se == pytest.approx(2.5, abs=0.1)
    assert real.class_edge_pp == pytest.approx(6.0 * 16 / (16 + 6.25), abs=0.4)
    assert real.lower_bound_pp < 0 and real.games_to_verdict == 225
    # The same 400 legs packed two to a game: the same mean, the error of 200 games, less believed.
    packed = cell_stats(_legs(400, 0.56, per_game=2), rule.edge_prior_sd)[("L", "m")]
    assert packed.n == 400 and packed.games == 200
    assert packed.raw_class_edge_pp == pytest.approx(6.0, abs=0.3)
    assert packed.raw_class_edge_se == pytest.approx(3.54, abs=0.1)
    assert packed.class_edge_pp == pytest.approx(6.0 * 16 / (16 + 12.5), abs=0.4)
    assert packed.games_to_verdict == 425
    # 700 games at +6pp clears z = 3 and is proven.
    proven = cell_stats(_legs(700, 0.56), rule.edge_prior_sd)[("L", "m")]
    assert proven.lower_bound_pp > 0 and proven.games_to_verdict == 0
    # The same edge over 100 legs is believed at ~2.3pp and is not decided.
    thin = cell_stats(_legs(100, 0.56), rule.edge_prior_sd)[("L", "m")]
    assert thin.class_edge_pp == pytest.approx(2.3, abs=0.2)
    assert thin.lower_bound_pp < 0 and thin.games_to_verdict == 525
    # No edge: believed ~0; a negative edge has no verdict to wait for.
    assert abs(cell_stats(_legs(400, 0.50), rule.edge_prior_sd)[("L", "m")].class_edge_pp) < 0.5
    assert cell_stats(_legs(400, 0.46), rule.edge_prior_sd)[("L", "m")].games_to_verdict is None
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


def test_each_card_picks_by_its_own_rule_under_the_same_caps_and_timing():
    rule = Rule(max_legs=5, max_combined=5.0)
    stats = {("X", "m"): cell_stats(_legs(400, 0.56), rule.edge_prior_sd)[("L", "m")]}  # X has a real edge
    cut, tip = "2026-12-01T21:00:00Z", "2026-12-01T23:00:00Z"
    legs = [
        _leg("X", "g1", 9.0, 1.91, cut, tip),
        _leg("X", "g1", 2.0, 1.91, cut, tip),                                     # same game, smaller claim
        _leg("X", "g2", 3.0, 1.91, "2026-12-01T21:30:00Z", "2026-12-01T23:30:00Z"),
        _leg("X", "g3", 3.0, 1.91, "2026-12-01T22:00:00Z", "2026-12-01T20:00:00Z"),  # frozen after g1 tips
        _leg("X", "g4", 3.0, 9.00, cut, tip),                                     # combined odds cap
        _leg("Y", "g5", 12.0, 1.91, cut, tip),                                    # no read: market minus hold
    ]
    # EDGE: value only. The size of the claim changes nothing: both g1 legs carry the same
    # adjusted probability, which is the cell's believed edge over the market.
    chosen, combined, positive = compose(legs, stats, rule, SPEC["edge"], a=1.0)
    assert [leg["game"] for leg in chosen] == ["g1", "g2"]
    assert legs[0]["p_adj"] == legs[1]["p_adj"] == pytest.approx(0.5 + stats[("X", "m")].class_edge_pp / 100.0)
    assert combined == pytest.approx(1.91 * 1.91)
    assert all(leg["league"] == "X" for leg in positive)
    # MODEL: the biggest claims first, whatever the cell says; g3 and g4 still fall to timing and the odds cap.
    chosen, combined, _ = compose(legs, stats, rule, SPEC["model"])
    assert [leg["game"] for leg in chosen] == ["g5", "g1"] and combined == pytest.approx(1.91 * 1.91)
    # BANKER: favourites only, the strongest three, whatever the model claims; 50/50 legs never qualify.
    assert compose(legs, stats, rule, SPEC["banker"])[0] == []
    favs = [_leg("X", f"f{i}", 0.0, price, cut, tip, p_market=p) for i, (p, price) in enumerate(
        [(0.72, 1.30), (0.66, 1.45), (0.62, 1.55), (0.61, 1.58), (0.59, 1.65)])]
    chosen, combined, _ = compose(favs, {}, rule, SPEC["banker"])
    assert [leg["game"] for leg in chosen] == ["f0", "f1", "f2"] and combined == pytest.approx(1.30 * 1.45 * 1.55)
    assert compose([favs[4]], {}, rule, SPEC["banker"])[0] == []  # 59% is not a banker


def test_walk_forward_cards_controller_and_lock(tmp_path, monkeypatch, capsys):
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
    # Day 1: MODEL takes both legs, biggest claim first; BANKER finds one favourite, which is not an acca;
    # nothing is proven, so EDGE is silent. Day 2 has one leg, which cannot form an acca either.
    rule = Rule(feedback_min=2)
    pool, implausible = load_pool(localdata, grades, probability="calibrated", rule=rule)
    assert implausible == 1 and set(pool) == {"2026-12-01", "2026-12-02"}
    record = walk_forward(pool, rule)
    assert [{k: len(v["legs"]) for k, v in r["cards"].items()} for r in record] == [
        {"model": 2, "banker": 0, "edge": 0}, {"model": 0, "banker": 0, "edge": 0}]
    assert [leg["home"] for leg in record[0]["cards"]["model"]["legs"]] == ["Home B", "Home A"]
    assert record[0]["cards"]["model"]["profit"] == -1.0  # the Home B moneyline leg lost
    assert record[1]["stats"][("test_league", "moneyline")].n == 1  # only earlier dates feed the read

    # Fewer than ten graded legs is no read at all, whatever the prior says.
    open_rule = Rule(feedback_min=1, edge_prior_sd=1000.0)
    pool_open, _ = load_pool(localdata, grades, probability="calibrated", rule=open_rule)
    assert walk_forward(pool_open, open_rule)[1]["cards"]["edge"]["legs"] == []
    assert walk_forward(pool_open, open_rule)[1]["stats"][("test_league", "moneyline")].class_edge_pp == 0.0

    # Wiring from cell read -> EDGE ticket -> controller -> settlement, on a synthetic cell: day 1 settles
    # 12 legs (10 won, p_market 50%); day 2 offers two legs of that cell. Under the default prior the read is
    # ~2.4pp and nothing clears the bar; with the prior opened wide the EDGE acca wins and the controller reacts.
    def dated(date, games, wins):
        return [{"league": "L", "market": "m", "game": f"{date}-g{index}", "date": date, "p_market": 0.5,
                 "edge": 3.0, "p": 0.53, "price": 1.91, "n": 100, "home": "H", "away": "A", "selection": "home",
                 "line": None, "book": "B", "cutoff": f"{date}T21:00:00Z", "tip": f"{date}T23:00:00Z",
                 "grade": (1.0 if index < wins else 0.0) if games != 2 else 1.0} for index in range(games)]
    synthetic = {"2026-12-01": dated("2026-12-01", 12, 10), "2026-12-02": dated("2026-12-02", 2, 2)}
    quiet = walk_forward(synthetic, Rule())
    assert [len(r["cards"]["model"]["legs"]) for r in quiet] == [2, 2]  # a ticket every day
    assert [len(r["cards"]["edge"]["legs"]) for r in quiet] == [0, 0]   # ...but not from EDGE without evidence
    assert all(len(r["cards"]["banker"]["legs"]) == 0 for r in quiet)   # 50/50 legs are not bankers
    assert all(r["a"] == 1.0 for r in walk_forward(synthetic, Rule(feedback_min=1)))  # MODEL legs never reach the controller
    assert quiet[1]["stats"][("L", "m")].class_edge_pp == pytest.approx(100 * (10 / 12 - 0.5) * 16 / (16 + 100 ** 2 * 0.25 / 12), abs=0.05)
    fired = walk_forward(synthetic, Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert fired[0]["cards"]["edge"]["legs"] == [] and fired[0]["a"] == 1.0
    edge = fired[1]["cards"]["edge"]
    assert [leg["game"] for leg in edge["legs"]] == ["2026-12-02-g0", "2026-12-02-g1"]
    assert edge["combined"] == pytest.approx(1.91 * 1.91) and edge["profit"] == pytest.approx(1.91 * 1.91 - 1.0)
    assert fired[1]["a"] == 1.0
    chosen, combined = edge["legs"], edge["combined"]
    assert settle([chosen[0], {**chosen[1], "grade": 0.0}], combined) == -1.0   # a loss settles at -1
    assert settle([chosen[0], {**chosen[1], "grade": None}], combined) is None  # undecided stays open
    assert leg_profit({"grade": None, "price": 1.5}) is None and leg_profit({"grade": 1.0, "price": 1.5}) == pytest.approx(0.5)
    # A third date inherits the controller: two winning EDGE legs -> a at its floor.
    third = walk_forward({**synthetic, "2026-12-03": dated("2026-12-03", 2, 2)}, Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert third[2]["a"] == pytest.approx(Rule().a_min)

    # Controller: silent until feedback_min legs, then up after losses, down after wins, clipped, neutral at break-even.
    rule = Rule(feedback_min=2)
    assert controller_multiplier([-1.0], rule) == 1.0
    assert controller_multiplier([-1.0, -1.0], rule) == pytest.approx(1.5)
    assert controller_multiplier([1.0] * 50, rule) == pytest.approx(rule.a_min)
    assert controller_multiplier([-1.0, 1.0] * 25, rule) == pytest.approx(1.0)

    # The file: three cards, each with its ticket and its own record, then the evidence footer.
    card = render(fired, Rule(feedback_min=1, edge_prior_sd=1000.0))
    lines = card.splitlines()
    assert lines[0] == "MA GOLIDE AUTO TICKETS · 2026-12-02" and lines[1] == "=" * len(lines[0])
    assert lines[3].startswith("MODEL · the model's most confident calls")
    assert lines[4] == "  2 legs @ 3.648 · 1.000u · RESULT WON +2.648u"
    assert lines[5] == "  L       H vs A  M HOME              @1.910  B" and lines[6] == lines[5]
    assert lines[7] == "  RECORD  2 days · 2 tickets · 2 won, 0 lost, 0 open · bank 105.296u"
    assert lines[9].startswith("BANKER · ") and lines[10] == "  no bet — fewer than 2 favourites at 60%+ today"
    assert lines[11] == "  RECORD  2 days · no tickets · bank 100.000u"
    assert lines[13].startswith("EDGE · ") and lines[14] == "  2 legs @ 3.648 · 1.000u · RESULT WON +2.648u"
    assert lines[17] == "  RECORD  2 days · 1 ticket · 1 won, 0 lost, 0 open · bank 102.648u"
    assert lines[19] == "CLOSEST TO PROVING AN EDGE"
    assert lines[20].startswith("  L / m ") and " 12 games  hit 83.3% vs market 50.0% " in lines[20]
    assert lines[20].endswith("~9 games to go") and len(lines) == 23
    assert not any("pp" in ln or "clip(" in ln for ln in lines), "no formulas on the card"
    # Under the default prior EDGE says so instead of faking a ticket; MODEL still places one every day.
    qlines = render(quiet, Rule()).splitlines()
    assert qlines[4] == "  2 legs @ 3.648 · 1.000u · RESULT WON +2.648u"
    assert qlines[14] == "  no bet — nothing proven yet" and qlines[17] == "CLOSEST TO PROVING AN EDGE"
    first = render(quiet[:1], Rule())
    assert "CLOSEST" not in first and "1 day ·" in first
    # A cell sitting exactly on the market: nothing ahead, and the card says so.
    flat = {("L", "m"): cell_stats(_legs(400, 0.50), Rule().edge_prior_sd)[("L", "m")]}
    assert "none yet: no league/market with 10+ settled legs is beating the market" in render([{**quiet[1], "stats": flat}], Rule())
    # Every card can be empty: each says why, in its own words, and the record stays honest.
    empty = {k: {"legs": [], "combined": 1.0, "profit": None} for k in SPEC}
    tlines = render([{**quiet[1], "cards": empty}], Rule()).splitlines()
    assert [ln for ln in tlines if ln.startswith("  no bet — ")] == [
        "  no bet — fewer than 2 eligible legs today", "  no bet — fewer than 2 favourites at 60%+ today",
        "  no bet — nothing proven yet"]
    assert tlines.count("  RECORD  1 day · no tickets · bank 100.000u") == 3
    # A pending ticket says so.
    pending = render([{**fired[1], "cards": {**fired[1]["cards"], "edge": {**edge, "profit": None}}}],
                     Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert "  2 legs @ 3.648 · 1.000u · RESULT pending" in pending.splitlines() and "1 open" in pending

    # Card and CLI: write guard, then write-once lock.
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


def test_closing_line_reads_every_settled_leg_by_game_and_names_line_moves():
    from scripts.magolide_ticket import render, walk_forward

    def leg(game, grade, p_market, close, market="moneyline", selection="home", line=None):
        return {"league": "L", "date": "2026-12-05", "game": game, "home": "H", "away": "A", "market": market,
                "selection": selection, "line": line, "price": 1.91, "book": "B", "p": 0.55, "p_market": p_market,
                "edge": 0.0, "n": 100, "cutoff": "2026-12-05T00:00:00Z", "tip": "2026-12-05T01:00:00Z",
                "grade": grade, "close": close}

    pool = {"2026-12-05": [
        # Two games with a close on our line: +4.4 and -2.0 points of devigged price -> mean +1.2, games +-3.2.
        leg("g1", 1.0, 0.55, {"price": 1.95, "opposite_price": 2.00, "same_line": True, "line": None}),
        leg("g2", 0.0, 0.50, {"price": 1.85, "opposite_price": 2.00, "same_line": True, "line": None}),
        # The line moved: more points to the picked side is toward us; a higher total for UNDER is against us.
        leg("g3", 1.0, 0.50, {"price": None, "opposite_price": None, "same_line": False, "line": 2.5},
            market="spread", selection="away", line=-1.5),
        leg("g4", 0.0, 0.50, {"price": None, "opposite_price": None, "same_line": False, "line": 152.5},
            market="total", selection="under", line=150.5),
        # Settled without a close, and still pending: neither counts anywhere.
        leg("g5", 1.0, 0.50, None),
        leg("g6", None, 0.50, {"price": 1.95, "opposite_price": 2.00, "same_line": True, "line": None}),
    ]}
    lines = render(walk_forward(pool, Rule()), Rule(), pool).splitlines()
    assert "CLOSING LINE  2 settled legs with a close on our line · frozen price vs close +1.2 ±3.2 · beat it on 1 of 2" in lines
    assert "              line moved toward us on 1 leg, against us on 1" in lines
    assert lines.index("CLOSING LINE  2 settled legs with a close on our line · frozen price vs close +1.2 ±3.2 · beat it on 1 of 2") < lines.index("TODAY    6 eligible leg(s): odds ≥ 1.30, claimed value ≤ 15% · edge bar 2.0% (a = 1.00) · τ 4.0 pts is a stated prior")
    # Without any close the block says so in one line, and with no pool at all it is silent.
    bare = render(walk_forward({"2026-12-05": [leg("g7", 1.0, 0.5, None)]}, Rule()), Rule(), {"2026-12-05": [leg("g7", 1.0, 0.5, None)]}).splitlines()
    assert "CLOSING LINE  no closing prices captured yet" in bare
    assert not any(ln.startswith("CLOSING LINE") for ln in render(walk_forward(pool, Rule()), Rule()).splitlines())
