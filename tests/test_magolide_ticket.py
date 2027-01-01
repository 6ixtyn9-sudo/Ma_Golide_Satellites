"""Magolide Auto Ticket: the evidence detector, active/disabled cards, and controller."""
import json

import pytest

from scripts.magolide_ticket import (
    CARDS, Rule, adjusted_value, card_ledger, cell_stats, claimed_edge_slopes, compose, controller_multiplier,
    lanes_short_of_history, leg_profit, load_pool, performance_text, render, settle, settle_existing, walk_forward,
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
    # INVERTED: MODEL's mirror -- the smallest claims first under the same caps and timing,
    # so g1 contributes its +2.0 leg rather than MODEL's +9.0 one.
    chosen, combined, _ = compose(legs, stats, rule, SPEC["inverted"])
    assert [leg["game"] for leg in chosen] == ["g1", "g2"] and combined == pytest.approx(1.91 * 1.91)
    assert chosen[0]["edge"] == 2.0
    # BANKER: favourites only, the strongest three, whatever the model claims; 50/50 legs never qualify.
    assert compose(legs, stats, rule, SPEC["banker"])[0] == []
    favs = [_leg("X", f"f{i}", 0.0, price, cut, tip, p_market=p) for i, (p, price) in enumerate(
        [(0.72, 1.30), (0.66, 1.45), (0.62, 1.55), (0.61, 1.58), (0.59, 1.65)])]
    chosen, combined, _ = compose(favs, {}, rule, SPEC["banker"])
    assert [leg["game"] for leg in chosen] == ["f0", "f1", "f2"] and combined == pytest.approx(1.30 * 1.45 * 1.55)
    assert compose([favs[4]], {}, rule, SPEC["banker"])[0] == []  # 59% is not a banker


def test_walk_forward_cards_controller_and_file(tmp_path, monkeypatch, capsys):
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
        "2026-12-02": {"g3": g("2026-12-02T23:30:00Z", "2026-12-02T21:00:00Z",
                               [_row("moneyline", "home", None, 0.70, 1.60, home="Home C", away="Away C")])},
    }}
    (league / "pick_lifecycle_state.json").write_text(json.dumps(state), encoding="utf-8")
    from scripts.clv_gate_report import card_grades

    grades = card_grades(localdata)
    # Day 1's legs tip at 23:00 and 23:30, so with the evening freeze at 22:00 both are placeable
    # there and nothing is at midday: MODEL takes them, biggest claim first, in one acca; with both
    # games then used, BANKER and INVERTED, which pick after it, have nothing left; nothing is
    # proven, so EDGE is silent. Day 2 has one leg, which is no acca when singles are disabled.
    rule = Rule(feedback_min=2, evening_freeze_hour=22, allow_singles=False)
    pool, implausible = load_pool(localdata, grades, probability="calibrated", rule=rule)
    assert implausible == 1 and set(pool) == {"2026-12-01", "2026-12-02"}
    record = walk_forward(pool, rule)
    shape = [{k: [(t["freeze"], len(t["legs"])) for t in v["tickets"]] for k, v in r["cards"].items()} for r in record]
    assert shape == [{"edge": [], "model": [("evening", 2)], "banker": [], "inverted": []},
                     {"edge": [], "model": [], "banker": [], "inverted": []}]
    assert record[0]["freezes"] == {"midday": {"utc": "10:00 UTC", "legs": 0}, "afternoon": {"utc": "15:00 UTC", "legs": 0},
                                   "evening": {"utc": "22:00 UTC", "legs": 2}, "late": {"utc": "00:00 UTC next day", "legs": 0}}
    model = record[0]["cards"]["model"]["tickets"][0]
    assert [leg["home"] for leg in model["legs"]] == ["Home B", "Home A"]
    assert model["profit"] == -1.0  # the Home B moneyline leg lost
    assert record[1]["stats"][("test_league", "moneyline")].n == 1  # only earlier dates feed the read
    # At the default 23:00 evening freeze the 23:00 tip is no longer placeable: one leg, no acca.
    assert walk_forward(pool, Rule(feedback_min=2, allow_singles=False))[0]["cards"]["model"]["tickets"] == []

    # Fewer than ten graded legs is no read at all, whatever the prior says.
    open_rule = Rule(feedback_min=1, edge_prior_sd=1000.0)
    pool_open, _ = load_pool(localdata, grades, probability="calibrated", rule=open_rule)
    assert walk_forward(pool_open, open_rule)[1]["cards"]["edge"]["tickets"] == []
    assert walk_forward(pool_open, open_rule)[1]["stats"][("test_league", "moneyline")].class_edge_pp == 0.0

    # Wiring from cell read -> EDGE ticket -> controller -> settlement, on a synthetic cell: day 1 settles
    # 12 legs (10 won, p_market 50%); day 2 offers two legs of that cell. Under the default prior the read is
    # ~2.4pp and nothing clears the bar; with the prior opened wide the EDGE acca wins and the controller reacts.
    def dated(date, games, wins):
        return [{"league": "L", "market": "m", "game": f"{date}-g{index}", "date": date, "p_market": 0.5,
                 "edge": 3.0, "p": 0.53, "price": 1.91, "n": 100, "home": "H", "away": "A", "selection": "home",
                 "line": None, "book": "B", "cutoff": f"{date}T21:00:00Z", "tip": f"{date}T23:30:00Z",
                 "grade": (1.0 if index < wins else 0.0) if games != 2 else 1.0} for index in range(games)]
    synthetic = {"2026-12-01": dated("2026-12-01", 12, 10), "2026-12-02": dated("2026-12-02", 2, 2)}
    quiet = walk_forward(synthetic, Rule())

    def tickets(day, key):
        return day["cards"][key]["tickets"]

    # A ticket every day, at the evening freeze (the legs freeze at 21:00 and tip at 23:30): one two-leg
    # acca on the twelve-leg day too, since a card places one acca per freeze and 1.91 cubed breaks the cap.
    assert [(t["freeze"], len(t["legs"])) for r in quiet for t in tickets(r, "model")] == [("evening", 2)] * 2
    assert [len(tickets(r, "edge")) for r in quiet] == [0, 0]        # ...but not from EDGE without evidence
    assert all(tickets(r, "banker") == [] for r in quiet)             # 50/50 legs are not bankers
    # INVERTED mirrors MODEL on the leftovers: day 1 MODEL only takes 2 of the 12
    # games (the combined-odds cap), so INVERTED places the next acca; day 2 MODEL
    # takes both games and INVERTED finds none.
    assert [(t["freeze"], len(t["legs"])) for r in quiet for t in tickets(r, "inverted")] == [("evening", 2)]
    assert all(r["a"] == 1.0 for r in walk_forward(synthetic, Rule(feedback_min=1)))  # MODEL legs never reach the controller
    assert quiet[1]["stats"][("L", "m")].class_edge_pp == pytest.approx(100 * (10 / 12 - 0.5) * 16 / (16 + 100 ** 2 * 0.25 / 12), abs=0.05)
    fired = walk_forward(synthetic, Rule(feedback_min=1, edge_prior_sd=1000.0))
    assert tickets(fired[0], "edge") == [] and fired[0]["a"] == 1.0
    edge = tickets(fired[1], "edge")[0]
    assert [leg["game"] for leg in edge["legs"]] == ["2026-12-02-g0", "2026-12-02-g1"]
    assert edge["combined"] == pytest.approx(1.91 * 1.91) and edge["profit"] == pytest.approx(1.91 * 1.91 - 1.0)
    assert fired[1]["a"] == 1.0
    assert tickets(fired[1], "model") == []  # EDGE picked first and took both games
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

    # The file: four cards in pick order, each with its two freeze lines and its own record, then the
    # evidence footer. Nothing is frozen by 10:00 on these days, so midday says so for every card.
    card = render(fired, Rule(feedback_min=1, edge_prior_sd=1000.0))
    lines = card.splitlines()
    nothing = "  midday · no bet — nothing frozen by 10:00 UTC was still to tip"
    nothing_afternoon = "  afternoon · no bet — nothing frozen by 15:00 UTC was still to tip"
    nothing_late = "  late · no bet — nothing frozen by 00:00 UTC next day was still to tip"
    assert lines[0] == "MA GOLIDE AUTO TICKETS · 2026-12-02" and lines[1] == "=" * len(lines[0])
    assert lines[3].startswith("EDGE · only legs whose league/market has proven") and lines[4] == nothing
    assert lines[5] == nothing_afternoon
    assert lines[6] == "  evening · 2 legs @ 3.648 · 1.000u · RESULT ✅ WON +2.648u"
    # Each leg carries the lane cards' mark: here the float grade alone (no badge was read back).
    assert lines[7] == "  L       H vs A  M HOME              @1.910  B  · ✅ WIN" and lines[8] == lines[7]
    assert lines[9] == nothing_late
    assert lines[10] == "  DAY     1 ticket · 1 won, 0 lost, 0 open · net +2.648u"
    assert lines[12].startswith("MODEL · the model's most confident calls") and lines[13] == nothing
    assert lines[14] == nothing_afternoon
    assert lines[15] == "  evening · no bet — no qualifying eligible pick left" and lines[16] == nothing_late
    assert lines[17] == "  DAY     no tickets"
    assert lines[19].startswith("BANKER · a market baseline") and lines[20] == nothing
    assert lines[21] == nothing_afternoon
    assert lines[22] == "  evening · no bet — no favourite at 60%+ left" and lines[23] == nothing_late
    assert lines[24] == "  DAY     no tickets"
    # INVERTED is the fourth block: at today's freezes EDGE took day 2's games and MODEL
    # day 1's, so it finds nothing left; its record carries its own day-1 acca.
    assert lines[26].startswith("INVERTED · MODEL's mirror") and lines[27] == nothing
    assert lines[28] == nothing_afternoon
    assert lines[29] == "  evening · no bet — no qualifying eligible pick left" and lines[30] == nothing_late
    assert lines[31] == "  DAY     no tickets"
    assert lines[33] == "CLOSEST TO PROVING AN EDGE"
    assert lines[34].startswith("  L / m ") and " 12 games  hit 83.3% vs market 50.0% " in lines[34]
    assert lines[34].endswith("~9 games to go")
    assert lines[36].startswith("TODAY    2 eligible leg(s)") and "edge bar 2.0% (a = 1.00)" in lines[36]
    assert lines[37] == ("RULES    four freezes a day, 10:00 UTC, 15:00 UTC, 23:00 UTC and 00:00 UTC next day: each card "
                         "places at most one paper ticket per freeze from legs frozen by then and still to tip; "
                         "singles allowed, one game per ticket, cards picking in order EDGE → MODEL → BANKER → INVERTED · "
                         "this file is re-composed at every tick; a placed ticket never changes, its result does · "
                         "each card closes with its own day; the running bank is auto_ticket_performance.txt")
    assert len(lines) == 38
    assert not any("pp" in ln or "clip(" in ln for ln in lines), "no formulas on the card"
    # Under the default prior EDGE says so instead of faking a ticket; MODEL still places one every day.
    qlines = render(quiet, Rule()).splitlines()
    assert qlines[6] == "  evening · no bet — nothing proven yet"
    assert qlines[13] == "  evening · 2 legs @ 3.648 · 1.000u · RESULT ✅ WON +2.648u"
    assert qlines[17] == "  DAY     1 ticket · 1 won, 0 lost, 0 open · net +2.648u"
    assert qlines[33] == "CLOSEST TO PROVING AN EDGE"
    first = render(quiet[:1], Rule())
    assert "CLOSEST" not in first and "  DAY     1 ticket" in first
    # A cell sitting exactly on the market: nothing ahead, and the card says so.
    flat = {("L", "m"): cell_stats(_legs(400, 0.50), Rule().edge_prior_sd)[("L", "m")]}
    assert "none yet: no league/market with 10+ settled legs is beating the market" in render([{**quiet[1], "stats": flat}], Rule())
    # Every card can be empty at a freeze: each says why, in its own words, and the record stays honest.
    empty = {k: {"tickets": []} for k in SPEC}
    tlines = render([{**quiet[1], "cards": empty}], Rule()).splitlines()
    assert [ln for ln in tlines if " · no bet — " in ln] == [
        nothing, nothing_afternoon, "  evening · no bet — nothing proven yet", nothing_late,
        nothing, nothing_afternoon, "  evening · no bet — no qualifying eligible pick left", nothing_late,
        nothing, nothing_afternoon, "  evening · no bet — no favourite at 60%+ left", nothing_late,
        nothing, nothing_afternoon, "  evening · no bet — no qualifying eligible pick left", nothing_late]
    assert tlines.count("  DAY     no tickets") == 4
    # A pending ticket says so.
    pending = render([{**fired[1], "cards": {**fired[1]["cards"], "edge": {"tickets": [{**edge, "profit": None}]}}}],
                     Rule(feedback_min=1, edge_prior_sd=1000.0))
    # A pending ticket says so, with the lane cards' open mark.
    assert "  evening · 2 legs @ 3.648 · 1.000u · RESULT ⏳ pending" in pending.splitlines() and "1 open" in pending
    # The card's last line names the lanes still short of a first forecast, from the status file each
    # lane writes beside its picks; a lane at or past the floor, or without a file, is not listed.
    for lane, have in (("australia_nbl", 23), ("cba", 124), ("japan_b_one", 33)):
        (localdata / lane).mkdir()
        (localdata / lane / "history_status.json").write_text(json.dumps({"reconciled_finals": have, "first_forecast_floor": 40}))
    assert lanes_short_of_history(localdata) == ["australia_nbl 23/40", "japan_b_one 33/40"]
    assert render(quiet, Rule()).splitlines()[-1].startswith("RULES    ")
    assert render(quiet, Rule(), waiting=lanes_short_of_history(localdata)).splitlines()[-1] == (
        "HISTORY  lanes still short of a first forecast (reconciled finals on file / floor): australia_nbl 23/40 · japan_b_one 33/40")

    # Card and CLI: the write guard, then the file is written on every run. There is no lock: a later
    # tick with more frozen legs re-composes the same date instead of refusing.
    import scripts.magolide_ticket as m
    monkeypatch.delenv("ALLOW_MAGOLIDE_WRITES", raising=False)
    monkeypatch.setattr("sys.argv", ["magolide_ticket.py", "--localdata", str(localdata), "--write", "--no-allow-singles"])
    with pytest.raises(SystemExit):
        m.main()
    capsys.readouterr()
    monkeypatch.setenv("ALLOW_MAGOLIDE_WRITES", "true")
    m.main()
    assert "wrote" in capsys.readouterr().out
    target = localdata / "magolide" / "auto_ticket_2026-12-02.txt"
    first_text = target.read_text(encoding="utf-8")
    assert "Home C" not in first_text  # one leg alone was no ticket
    state["frozen_by_date"]["2026-12-02"]["g4"] = g(
        "2026-12-02T23:30:00Z", "2026-12-02T21:30:00Z", [_row("moneyline", "home", None, 0.70, 1.60, home="Home D", away="Away D")])
    (league / "pick_lifecycle_state.json").write_text(json.dumps(state), encoding="utf-8")
    m.main()
    again = capsys.readouterr().out
    assert "wrote" in again and "locked" not in again
    rewritten = target.read_text(encoding="utf-8")
    assert rewritten != first_text and "Home C vs Away C" in rewritten and "Home D vs Away D" in rewritten


def test_default_daily_action_accepts_single_at_the_15_utc_freeze():
    rule = Rule()
    assert rule.allow_singles is True
    assert rule.afternoon_freeze_hour == 15
    leg = _leg("L", "european-game", -2.0, 1.43, "2026-12-07T15:00:00Z", "2026-12-07T17:00:00Z",
               p_market=0.636)
    day = walk_forward({"2026-12-07": [leg]}, rule)[0]
    ticket = day["cards"]["model"]["tickets"]
    assert [(t["freeze"], len(t["legs"])) for t in ticket] == [("afternoon", 1)]
    assert day["freezes"]["afternoon"]["utc"] == "15:00 UTC"
    assert day["freezes"]["afternoon"]["legs"] == 1


def test_each_card_places_one_acca_per_freeze_and_no_game_is_on_two():
    """One card, one acca per freeze: midday, afternoon, evening and late accas, and games between or after belong to none."""
    rule = Rule()
    morning = ("2026-12-05T08:00:00Z", "2026-12-05T11:00:00Z")   # frozen by 10:00, tips 11:00 → midday
    between = ("2026-12-05T14:00:00Z", "2026-12-05T14:45:00Z") # frozen after midday; tips before 15:00 → neither
    afternoon = ("2026-12-05T15:00:00Z", "2026-12-05T17:30:00Z")  # frozen by 15:00, tips 17:30 → afternoon
    evening = ("2026-12-05T21:00:00Z", "2026-12-05T23:30:00Z")   # frozen by 23:00, tips 23:30 → evening
    after = ("2026-12-05T23:30:00Z", "2026-12-05T23:45:00Z")     # frozen after 23:00, tips before 00:00 → neither
    night = ("2026-12-05T22:00:00Z", "2026-12-06T01:00:00Z")     # frozen by 23:00, tips 01:00 → evening or late
    late = ("2026-12-06T00:00:00Z", "2026-12-06T02:30:00Z")      # frozen by 00:00 next day, tips 02:30 → late

    def leg(game, slot, *, p_market=0.5, price=1.91, edge=3.0):
        return _leg("L", game, edge, price, slot[0], slot[1], p_market=p_market)

    pool = {"2026-12-05": [
        # Morning (midday acca): four 50/50 games.
        leg("m1", morning), leg("m2", morning), leg("m3", morning), leg("m4", morning),
        # A game that tips between midday and afternoon, and one frozen after the evening freeze and tipped
        # before midnight: no acca can hold them.
        leg("b1", between, edge=9.0), leg("b2", after, edge=9.0),
        # Afternoon slate: six 50/50 games tipping 17:30.
        leg("a1", afternoon), leg("a2", afternoon), leg("a3", afternoon), leg("a4", afternoon),
        leg("a5", afternoon), leg("a6", afternoon),
        # Evening slate: six 50/50 games, plus the game of the night with the biggest claim, which tips at
        # 01:00 and so is placeable at the evening freeze and the late one alike.
        leg("e3", evening), leg("e4", evening), leg("e5", evening), leg("e6", evening), leg("e7", evening), leg("e8", evening),
        leg("x1", night, edge=4.0),
        # Late slate: six 50/50 games tipping at 02:30.
        leg("l1", late), leg("l2", late), leg("l3", late), leg("l4", late), leg("l5", late), leg("l6", late),
    ]}
    day = walk_forward(pool, rule)[0]
    cards = day["cards"]

    def accas(key):
        return [(t["freeze"], [leg["game"] for leg in t["legs"]]) for t in cards[key]["tickets"]]

    played = [leg["game"] for v in cards.values() for t in v["tickets"] for leg in t["legs"]]
    assert len(played) == len(set(played))  # no game on two tickets, whatever the freeze
    # MODEL takes the first two of each freeze; INVERTED, picking last, mirrors it on
    # the next two of the same freezes -- still one ticket per card per freeze.
    assert set(played) == {"m1", "m2", "m3", "m4", "a1", "a2", "a3", "a4",
                           "x1", "e3", "e4", "e5", "l1", "l2", "l3", "l4"}
    assert len(played) == 16
    # b1 tips at 16:00, between the midday and afternoon freezes; b2 freezes at 23:30, after evening, and
    # tips at 23:45, before late: in no acca.
    assert "b1" not in played and "b2" not in played
    # Each freeze's leg count is what was frozen by it, still to tip after it, and not yet taken.
    assert day["freezes"] == {"midday": {"utc": "10:00 UTC", "legs": 4}, "afternoon": {"utc": "15:00 UTC", "legs": 6},
                              "evening": {"utc": "23:00 UTC", "legs": 7}, "late": {"utc": "00:00 UTC next day", "legs": 6}}
    # EDGE: every leg prices below its market chance, so without a proven cell there is nothing to bet.
    # The leftovers (a5, a6, e6-e8, l5, l6) stay off every ticket: one acca per card per freeze.
    assert accas("edge") == []
    # MODEL ranks the available legs at each freeze.
    assert accas("model") == [("midday", ["m1", "m2"]), ("afternoon", ["a1", "a2"]),
                               ("evening", ["x1", "e3"]), ("late", ["l1", "l2"])]
    # BANKER: no favourites today, so nothing at any freeze.
    assert accas("banker") == []
    # INVERTED: MODEL's mirror on the games MODEL left.
    assert accas("inverted") == [("midday", ["m3", "m4"]), ("afternoon", ["a3", "a4"]),
                                  ("evening", ["e4", "e5"]), ("late", ["l3", "l4"])]
    lines = render([day], rule).splitlines()
    # MODEL and INVERTED each show four acca freeze lines with the same combined odds.
    assert lines.count("  midday · 2 legs @ 3.648 · 1.000u · RESULT ⏳ pending") == 2
    assert lines.count("  afternoon · 2 legs @ 3.648 · 1.000u · RESULT ⏳ pending") == 2
    assert lines.count("  evening · 2 legs @ 3.648 · 1.000u · RESULT ⏳ pending") == 2       # MODEL (x1 and e3), INVERTED (e4, e5)
    assert lines.count("  late · 2 legs @ 3.648 · 1.000u · RESULT ⏳ pending") == 2
    assert not any(ln.startswith("  ticket ") for ln in lines)
    # Every leg of those open accas carries the lane cards' pending mark beside its price.
    leg_lines = [ln for ln in lines if " vs " in ln and "@1." in ln]
    assert len(leg_lines) == 16 and all(ln.endswith("  · ⏳ PENDING") for ln in leg_lines)
    assert lines.count("  DAY     4 tickets · 0 won, 0 lost, 4 open · net +0.000u") == 2  # MODEL + INVERTED
    assert lines.count("  DAY     no tickets") == 2  # EDGE + BANKER


def test_inverted_reads_the_leftovers_but_never_moves_another_cards_ticket(monkeypatch):
    """INVERTED claims only into its own ledger: EDGE, MODEL and BANKER compose
    byte-identical tickets with or without it in CARDS -- even when it holds a
    game MODEL wants at a later freeze."""
    import copy as _copy

    import scripts.magolide_ticket as mt

    rule = Rule()
    cut_early, tip_afternoon = "2026-12-05T14:00:00Z", "2026-12-05T17:30:00Z"
    cut_early, tip_late = "2026-12-05T14:00:00Z", "2026-12-05T23:30:00Z"
    cut_evening, tip_late2 = "2026-12-05T21:00:00Z", "2026-12-05T23:30:00Z"
    pool = {"2026-12-05": [
        _leg("L", "d", 12.0, 1.91, cut_early, tip_afternoon),  # afternoon-only, model's top call
        _leg("L", "e", 11.0, 1.91, cut_early, tip_afternoon),  # second: model's acca caps at 3.648 before "a"
        _leg("L", "a", 9.0, 1.91, cut_early, tip_late),        # frozen for afternoon AND evening
        _leg("L", "f", 3.0, 1.91, cut_evening, tip_late2),      # evening-only
    ]}
    full = walk_forward(_copy.deepcopy(pool), rule)

    def accas(record, key):
        return [[leg["game"] for leg in t["legs"]] for r in record for t in r["cards"][key]["tickets"]]

    # INVERTED holds the afternoon leftover "a" ...
    assert accas(full, "inverted") == [["a"]]
    # ... and MODEL still takes "a" at the evening freeze; a shared claim would have blocked it.
    assert accas(full, "model") == [["d", "e"], ["a", "f"]]
    assert accas(full, "edge") == [] and accas(full, "banker") == []

    monkeypatch.setattr(mt, "CARDS", tuple(c for c in mt.CARDS if c.key != "inverted"))
    bare = walk_forward(_copy.deepcopy(pool), rule)
    for key in ("edge", "model", "banker"):
        assert accas(full, key) == accas(bare, key), key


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


def test_legs_and_tickets_carry_the_lane_cards_grade_marks(tmp_path):
    """Each leg shows its lane card's grade badge verbatim; each ticket's mark follows its profit.

    Badges are read back from the lane cards, never re-derived here, so the two cards cannot disagree
    about a settled pick. A pushed leg is settled on its card but is neither a win nor a loss for the
    acca, so ``settle`` keeps that ticket open; the leg line still says why.
    """
    localdata = tmp_path / "localdata"
    league = localdata / "tl"
    league.mkdir(parents=True)

    def pick(date, home, market, selection, line, p, price, badge):
        number = f" {line}" if line is not None else ""
        lifecycle = "FROZEN" if "PENDING" in badge else "SETTLED"
        return (f"  [m] {home} vs Away {home[-1]} · KO {date} 01:00 SAST\n"
                f"      {market.upper()} full_game{number} -> {selection.upper()} · p={p:.1%} (raw {p:.1%}) "
                f"@{price:.2f} DraftKings\n"
                f"      bucket=ELIGIBLE_CLEAN · grade={badge} · lifecycle={lifecycle}\n")

    # Day 1: a pushed spread beside a lost moneyline. Day 2: a winner beside an unsettled leg.
    # Day 3: two winners.
    slate = {
        "2026-12-01": [("Home A", "spread", "home", -3.5, 0.58, 1.95, "➖ PUSH"),
                       ("Home B", "moneyline", "home", None, 0.72, 1.30, "❌ LOSS")],
        "2026-12-02": [("Home C", "moneyline", "home", None, 0.70, 1.60, "⏳ PENDING"),
                       ("Home D", "moneyline", "home", None, 0.65, 1.50, "✅ WIN")],
        "2026-12-03": [("Home E", "moneyline", "home", None, 0.66, 1.50, "✅ WIN"),
                       ("Home F", "moneyline", "home", None, 0.64, 1.55, "✅ WIN")],
    }
    state = {"frozen_by_date": {}}
    for date, rows in slate.items():
        (league / f"picks_{date}.txt").write_text(
            "# picks\n" + "".join(pick(date, *row) for row in rows), encoding="utf-8")
        state["frozen_by_date"][date] = {
            home: {"scheduled_utc": f"{date}T23:30:00Z", "decision_cutoff_utc": f"{date}T21:00:00Z",
                   "rows": [_row(market, selection, line, p, price, home=home, away=f"Away {home[-1]}")]}
            for home, market, selection, line, p, price, _badge in rows}

    (league / "pick_lifecycle_state.json").write_text(json.dumps(state), encoding="utf-8")
    from scripts.clv_gate_report import card_badges, card_grades

    grades, badges = card_grades(localdata), card_badges(localdata)
    push = ("tl", "2026-12-01", "Home A", "Away A", "spread", "home", -3.5)
    assert badges[push] == "➖ PUSH" and grades[push] is None  # settled on the card, no win/loss for the statistics
    assert badges[("tl", "2026-12-01", "Home B", "Away B", "moneyline", "home", None)] == "❌ LOSS"
    assert ("tl", "2026-12-02", "Home C", "Away C", "moneyline", "home", None) not in badges  # pending: nothing yet

    rule = Rule(feedback_min=1)
    pool, _ = load_pool(localdata, grades, probability="calibrated", rule=rule, badges=badges)

    def model_block(day):
        lines = render([day], rule).splitlines()  # the card shows one day's accas and closes on that day
        return lines[next(i for i, ln in enumerate(lines) if ln.startswith("MODEL ·")):
                    next(i for i, ln in enumerate(lines) if ln.startswith("BANKER ·"))]

    def marks(block):
        # The lane field is 8 wide, so the matchup that follows it splits cleanly off the home name.
        return {" ".join(ln.split(" vs ")[0].split()[-2:]): ln.rsplit("· ", 1)[1]
                for ln in block if " vs " in ln and "@1." in ln}

    first, second, third = (model_block(day) for day in walk_forward(pool, rule))
    assert marks(first) == {"Home A": "➖ PUSH", "Home B": "❌ LOSS"}
    assert marks(second) == {"Home C": "⏳ PENDING", "Home D": "✅ WIN"}
    assert marks(third) == {"Home E": "✅ WIN", "Home F": "✅ WIN"}
    assert [ln.split("RESULT ")[1] for ln in first + second + third if "RESULT" in ln] == [
        "❌ LOST -1.000u",  # a lost leg settles the acca whatever the pushed one does
        "⏳ pending",       # a winner beside an unsettled leg stays open
        "✅ WON +1.325u",   # 1.50 x 1.55
    ]


#: A card as the tool wrote it before the marks existed: one ticket per card, no freeze labels.
OLD_CARD = """MA GOLIDE AUTO TICKETS · 2026-12-01
===================================

MODEL · the model's most confident calls, one per game, up to 5 legs, combined odds ≤ 5.00
  3 legs @ 4.329 · 1.000u · RESULT LOST -1.000u
  tl      Home A vs Away A        SPREAD -3.5 HOME    @1.950  DraftKings
  tl      Home B vs Away B        MONEYLINE HOME      @1.300  DraftKings
  tl      Home C vs Away C        MONEYLINE HOME      @1.760  DraftKings
  DAY     1 ticket · 0 won, 1 lost, 0 open · net -1.000u

BANKER · the day's 3 strongest favourites (market 60%+), one per game
  2 legs @ 1.740 · 1.000u · RESULT WON +0.740u
  nba_g_leagueMemphis Hustle vs Laketown Squadron    MONEYLINE HOME      @1.380  average
  nba_g_leagueTexas Legends vs Salt Lake City Stars  MONEYLINE HOME      @1.261  average
  DAY     1 ticket · 1 won, 0 lost, 0 open · net +0.740u

EDGE · only legs whose league/market has proven an edge over the market; otherwise no bet
  2 legs @ 3.000 · 1.000u · RESULT pending
  tl      Home D vs Away D        MONEYLINE HOME      @1.500  DraftKings
  tl      Home E vs Away E        MONEYLINE HOME      @2.000  DraftKings
  DAY     1 ticket · 0 won, 0 lost, 1 open · net +0.000u
"""


def test_settle_existing_marks_older_cards_in_place_and_nothing_else(tmp_path):
    """Older cards are never re-composed, so their marks are appended: each leg its lane card's badge,
    each ticket the mark for the result it already prints. A leg no lane card settles stays as it is,
    a lane name longer than its 8-column field still parses, and a second pass changes nothing."""
    from scripts.clv_gate_report import card_badges

    localdata = tmp_path / "localdata"
    for lane in ("tl", "nba_g_league"):
        (localdata / lane).mkdir(parents=True)
    (localdata / "tl" / "picks_2026-12-01.txt").write_text(
        "# picks\n"
        "  [m] Home A vs Away A · KO 2026-12-01 01:00 SAST\n"
        "      SPREAD full_game -3.5 -> HOME · p=58.0% (raw 58.0%) @1.95 DraftKings\n"
        "      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED\n"
        "  [m] Home B vs Away B · KO 2026-12-01 03:00 SAST\n"
        "      MONEYLINE full_game -> HOME · p=72.0% (raw 72.0%) @1.30 DraftKings\n"
        "      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED\n", encoding="utf-8")
    (localdata / "nba_g_league" / "picks_2026-12-01.txt").write_text(
        "# picks\n"
        "  [m] Memphis Hustle vs Laketown Squadron · KO 2026-12-01 01:00 SAST\n"
        "      MONEYLINE full_game -> HOME · p=70.0% (raw 70.0%) @1.38 DraftKings\n"
        "      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED\n"
        "  [m] Texas Legends vs Salt Lake City Stars · KO 2026-12-01 03:00 SAST\n"
        "      MONEYLINE full_game -> HOME · p=76.0% (raw 76.0%) @1.261 DraftKings\n"
        "      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED\n", encoding="utf-8")
    cards = localdata / "magolide"
    cards.mkdir()
    card = cards / "auto_ticket_2026-12-01.txt"
    card.write_text(OLD_CARD, encoding="utf-8")
    badges = card_badges(localdata)

    assert settle_existing(localdata, badges) == ["auto_ticket_2026-12-01.txt"]
    expected = OLD_CARD
    for before, after in [
        ("RESULT LOST -1.000u", "RESULT ❌ LOST -1.000u"),
        ("RESULT WON +0.740u", "RESULT ✅ WON +0.740u"),
        ("RESULT pending", "RESULT ⏳ pending"),
        ("SPREAD -3.5 HOME    @1.950  DraftKings", "SPREAD -3.5 HOME    @1.950  DraftKings  · ✅ WIN"),
        ("Home B vs Away B        MONEYLINE HOME      @1.300  DraftKings",
         "Home B vs Away B        MONEYLINE HOME      @1.300  DraftKings  · ❌ LOSS"),
        ("Laketown Squadron    MONEYLINE HOME      @1.380  average",
         "Laketown Squadron    MONEYLINE HOME      @1.380  average  · ✅ WIN"),
        ("Salt Lake City Stars  MONEYLINE HOME      @1.261  average",
         "Salt Lake City Stars  MONEYLINE HOME      @1.261  average  · ❌ LOSS"),
        # Each block closes with its own day and, under it, the card's running total.
        ("  DAY     1 ticket · 0 won, 1 lost, 0 open · net -1.000u\n",
         "  DAY     1 ticket · 0 won, 1 lost, 0 open · net -1.000u\n"
         "  BANK    99.000u · every settled ticket on this card to this day\n"),
        ("  DAY     1 ticket · 1 won, 0 lost, 0 open · net +0.740u\n",
         "  DAY     1 ticket · 1 won, 0 lost, 0 open · net +0.740u\n"
         "  BANK    100.740u · every settled ticket on this card to this day\n"),
        ("  DAY     1 ticket · 0 won, 0 lost, 1 open · net +0.000u\n",
         "  DAY     1 ticket · 0 won, 0 lost, 1 open · net +0.000u\n"
         "  BANK    100.000u · every settled ticket on this card to this day\n"),
    ]:
        assert expected.count(before) == 1, before
        expected = expected.replace(before, after)
    # Home C, D and E are on no lane card: their lines, and every other line, are exactly as they were.
    assert card.read_text(encoding="utf-8") == expected
    assert settle_existing(localdata, badges) == [] and card.read_text(encoding="utf-8") == expected


LANE_CARD = """# picks
  [m] Home A vs Away A · KO 2026-12-12 01:00 SAST
      MONEYLINE full_game -> HOME · p=72.0% (raw 72.0%) @1.74 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED
  [m] Home B vs Away B · KO 2026-12-12 03:00 SAST
      MONEYLINE full_game -> HOME · p=70.0% (raw 70.0%) @1.40 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
  [m] Home C vs Away C · KO 2026-12-12 05:00 SAST
      MONEYLINE full_game -> HOME · p=68.0% (raw 68.0%) @1.428 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
"""

SETTLING_CARD = """MA GOLIDE AUTO TICKETS · 2026-12-12
===================================

MODEL · the model's most confident calls, one per game, up to 5 legs, combined odds ≤ 5.00
  midday · 1 leg @ 1.740 · 1.000u · RESULT ⏳ pending
  tl      Home A vs Away A        MONEYLINE HOME      @1.740  DraftKings  · ⏳ PENDING
  DAY     1 ticket · 0 won, 0 lost, 1 open · net +0.000u

BANKER · a market baseline, not a model: favourites at 60%+ market chance, 3 per ticket
  afternoon · 2 legs @ 2.000 · 1.000u · RESULT ⏳ pending
  tl      Home B vs Away B        MONEYLINE HOME      @1.400  DraftKings  · ⏳ PENDING
  tl      Home C vs Away C        MONEYLINE HOME      @1.428  DraftKings  · ⏳ PENDING
  DAY     1 ticket · 0 won, 0 lost, 1 open · net +0.000u
"""


def test_a_printed_pending_mark_settles_once_the_lane_card_answers(tmp_path):
    """A card is written on its day and never re-composed, but its results are not its own opinion.

    The 2026-12-12 card printed a pending mark on a single that had lost: the
    page is the last tick's snapshot, and the pipeline never comes back to it.
    Every tick now reads the marks back from the lane cards and restates each
    ticket from the legs printed above it, so the page settles itself in place
    and its day line follows.
    """
    from scripts.clv_gate_report import card_badges

    localdata = tmp_path / "localdata"
    (localdata / "tl").mkdir(parents=True)
    (localdata / "tl" / "picks_2026-12-12.txt").write_text(LANE_CARD, encoding="utf-8")
    cards = localdata / "magolide"
    cards.mkdir()
    card = cards / "auto_ticket_2026-12-12.txt"
    card.write_text(SETTLING_CARD, encoding="utf-8")

    assert settle_existing(localdata, card_badges(localdata)) == ["auto_ticket_2026-12-12.txt"]
    text = card.read_text(encoding="utf-8")
    # The lost single: its mark and the ticket that stood on it.
    assert "  tl      Home A vs Away A        MONEYLINE HOME      @1.740  DraftKings  · ❌ LOSS" in text
    assert "  midday · 1 leg @ 1.740 · 1.000u · RESULT ❌ LOST -1.000u" in text
    assert "  DAY     1 ticket · 0 won, 1 lost, 0 open · net -1.000u" in text
    # The acca on two winners: the profit comes from the legs' own prices, 1.400 x 1.428.
    assert "  tl      Home B vs Away B        MONEYLINE HOME      @1.400  DraftKings  · ✅ WIN" in text
    assert "  afternoon · 2 legs @ 2.000 · 1.000u · RESULT ✅ WON +0.999u" in text
    assert "  DAY     1 ticket · 1 won, 0 lost, 0 open · net +0.999u" in text
    # Idempotent: a settled page is left exactly as it is.
    assert settle_existing(localdata, card_badges(localdata)) == []


def test_a_result_the_card_already_prints_is_not_re_derived_from_its_legs(tmp_path):
    """The receipt wins over a later reading of the same legs.

    Once a ticket prints a settled result, that is what it returned. Only a page
    still printed open is settled, so a grading correction upstream can never
    rewrite the outcome of an acca that was already placed and paid.
    """
    from scripts.clv_gate_report import card_badges

    localdata = tmp_path / "localdata"
    (localdata / "tl").mkdir(parents=True)
    (localdata / "tl" / "picks_2026-12-12.txt").write_text(LANE_CARD, encoding="utf-8")
    cards = localdata / "magolide"
    cards.mkdir()
    card = cards / "auto_ticket_2026-12-12.txt"
    # A winner whose second leg the lane card now grades a loss: the acca stands as printed.
    card.write_text(
        "MA GOLIDE AUTO TICKETS · 2026-12-12\n"
        "===================================\n"
        "\n"
        "BANKER · a market baseline, not a model: favourites at 60%+ market chance, 3 per ticket\n"
        "  afternoon · 2 legs @ 2.394 · 1.000u · RESULT ✅ WON +1.394u\n"
        "  tl      Home A vs Away A        MONEYLINE HOME      @1.740  DraftKings  · ✅ WIN\n"
        "  tl      Home B vs Away B        MONEYLINE HOME      @1.400  DraftKings  · ✅ WIN\n"
        "  DAY     1 ticket · 1 won, 0 lost, 0 open · net +1.394u\n"
        "  BANK    101.394u · every settled ticket on this card to this day\n", encoding="utf-8")

    assert settle_existing(localdata, card_badges(localdata)) == []
    text = card.read_text(encoding="utf-8")
    assert "RESULT ✅ WON +1.394u" in text and "DAY     1 ticket · 1 won, 0 lost, 0 open · net +1.394u" in text


def test_the_running_total_is_read_off_the_cards_and_outlives_the_pick_state(tmp_path):
    """The bank is the dated cards, not a re-derivation of a window the pipeline has since pruned.

    Recomputing history from the frozen pick state both loses the oldest slates
    (the state keeps about eight days) and restates the ones it keeps, so the
    same card showed 27 tickets one day and 23 the next. The cards never move:
    the running total is their sum and can only change when a leg settles.
    """
    from scripts.clv_gate_report import card_badges

    localdata = tmp_path / "localdata"
    (localdata / "tl").mkdir(parents=True)
    (localdata / "tl" / "picks_2026-12-12.txt").write_text(LANE_CARD, encoding="utf-8")
    cards = localdata / "magolide"
    cards.mkdir()
    (cards / "auto_ticket_2026-12-01.txt").write_text(
        "MA GOLIDE AUTO TICKETS · 2026-12-01\n"
        "===================================\n"
        "\n"
        "MODEL · the model's most confident calls, one per game, up to 5 legs, combined odds ≤ 5.00\n"
        "  evening · 2 legs @ 1.740 · 1.000u · RESULT ✅ WON +0.740u\n"
        "  tl      Home A vs Away A        MONEYLINE HOME      @1.740  DraftKings  · ✅ WIN\n"
        "  DAY     1 ticket · 1 won, 0 lost, 0 open · net +0.740u\n", encoding="utf-8")
    (cards / "auto_ticket_2026-12-12.txt").write_text(SETTLING_CARD, encoding="utf-8")
    badges = card_badges(localdata)

    assert settle_existing(localdata, badges) == ["auto_ticket_2026-12-01.txt", "auto_ticket_2026-12-12.txt"]
    # The bank is on the card as well as on the page: cumulative, so the older card keeps its own.
    assert "  BANK    100.740u · every settled ticket on this card to this day" in (
        cards / "auto_ticket_2026-12-01.txt").read_text(encoding="utf-8")
    assert "  BANK    99.740u · every settled ticket on this card to this day" in (
        cards / "auto_ticket_2026-12-12.txt").read_text(encoding="utf-8")
    text = performance_text(card_ledger(localdata, badges))
    assert "window   2026-12-01 .. 2026-12-12 · 2 dated cards · read back from the cards themselves" in text
    # MODEL: the settled winner on the first card, the lost single on the second.
    assert "MODEL" in text and "-0.260u" in text and "99.740u" in text
    assert "BANKER" in text and "+0.999u" in text
    assert "open tickets  none: every placed leg has a grade" in text


def test_the_freeze_grid_densifies_only_from_its_start_date():
    """A committed card keeps the four-slot grid it was placed under; the dense
    grid starts on the first date whose card is composed after it ships."""
    from datetime import datetime, timezone

    from scripts.magolide_ticket import FREEZE_GRID_START, FREEZES, FREEZES_DENSE, freeze_grid

    assert FREEZE_GRID_START == "2026-12-21"
    assert freeze_grid("2026-12-20") == FREEZES
    assert freeze_grid("2026-12-21") == FREEZES_DENSE
    rule = Rule()
    # The three added slots close the gaps the four-slot grid left: the US
    # afternoon wave, its evening, and tips after midnight.
    assert [name for name, _ in rule.grid_for("2026-12-21")] == [
        "midday", "afternoon", "us_afternoon", "us_evening", "evening", "late", "overnight"]
    assert rule.freeze_at("us_afternoon", "2026-12-21") == datetime(2026, 12, 21, 18, tzinfo=timezone.utc)
    assert rule.freeze_at("overnight", "2026-12-21") == datetime(2026, 12, 22, 2, tzinfo=timezone.utc)
    # The hours are read off the rule, so an override still moves its own slot.
    assert Rule(us_evening_freeze_hour=21).freeze_at("us_evening", "2026-12-21").hour == 21


def test_a_leg_frozen_in_the_gap_the_old_grid_left_reaches_a_card_once_the_grid_is_dense():
    """The evidence behind FREEZES_DENSE, as a behaviour: a leg that froze after
    the 15:00 slot for an 18:30 tip had no seat before, and has one at 18:00."""
    # frozen 16:30, tips 18:30 -- between the afternoon and evening slots.
    gap = ("2026-12-20T16:30:00Z", "2026-12-20T18:30:00Z")

    def leg(game, slot, edge=-9.0, price=1.91):
        return _leg("L", game, edge, price, slot[0], slot[1], p_market=0.5)

    thin = walk_forward({"2026-12-20": [leg("g1", gap), leg("g2", gap)]}, Rule())[0]
    # It froze after the 15:00 slot and tipped before the 23:00 one: no slot ever held it.
    assert set(thin["freezes"]) == {"midday", "afternoon", "evening", "late"}
    assert all(slot["legs"] == 0 for slot in thin["freezes"].values())
    assert not any(card["tickets"] for card in thin["cards"].values())

    # The same two legs, froze the same two hours before their tip, on the first
    # date the dense grid governs: the 18:00 slot seats them.
    dense = {"2026-12-21": [leg("g1", ("2026-12-21T16:30:00Z", "2026-12-21T18:30:00Z")),
                            leg("g2", ("2026-12-21T16:30:00Z", "2026-12-21T18:30:00Z"))]}
    day = walk_forward(dense, Rule())[0]
    assert day["freezes"]["us_afternoon"] == {"utc": "18:00 UTC", "legs": 2}
    placed = [(t["freeze"], [leg["game"] for leg in t["legs"]]) for card in day["cards"].values() for t in card["tickets"]]
    assert ("us_afternoon", ["g1", "g2"]) in placed
    lines = render([day], Rule()).splitlines()
    assert "RULES    seven freezes a day, 10:00 UTC, 15:00 UTC, 18:00 UTC, 22:00 UTC, 23:00 UTC, " \
           "00:00 UTC next day and 02:00 UTC next day" in "\n".join(lines)


def _slope_legs(league, n, true_slope, seed=7):
    """Graded legs whose win probability moves with the claimed edge.

    p_market is 0.50 throughout; the claimed edge sweeps -8pp..+18pp and the
    realised win rate follows ``0.5 + true_slope * claimed`` (clipped), so
    the OLS slope of (grade - p_market) on claimed recovers true_slope.
    """
    import random

    rng = random.Random(seed)
    legs = []
    for i in range(n):
        edge_pp = -12.0 + 24.0 * i / (n - 1)
        win_p = min(0.95, max(0.05, 0.5 + true_slope * edge_pp / 100.0))
        legs.append({
            "league": league, "market": "m", "p_market": 0.5, "edge": edge_pp,
            "game": f"{league}-g{i}", "grade": 1.0 if rng.random() < win_p else 0.0,
        })
    return legs


def test_claimed_edge_slopes_separate_toxic_signal_and_thin_leagues():
    """Issue #332: the slope read is per league, never pooled -- the global
    INVERTED lead is an NCAA_M-shaped artifact, so the diagnostic must be
    able to say 'toxic here, signal there' in the same breath."""
    prior = (
        _slope_legs("toxic_league", 800, -0.6)
        + _slope_legs("signal_league", 800, 0.6, seed=11)
        + _slope_legs("thin_league", 40, -0.6, seed=13)
    )
    slopes = claimed_edge_slopes(prior)
    assert set(slopes) == {"toxic_league", "signal_league"}  # thin league: no read
    toxic = slopes["toxic_league"]
    assert toxic["slope"] < -0.3
    assert toxic["slope"] + 1.96 * toxic["se"] < 0  # conclusively toxic
    signal = slopes["signal_league"]
    assert signal["slope"] > 0.3
    assert signal["slope"] - 1.96 * signal["se"] > 0  # conclusively signal


def _dated_pool(date, league, games, grade=1.0, edge=3.0, price=1.91):
    return [{
        "league": league, "market": "m", "game": f"{date}-{league}-g{i}", "date": date,
        "p_market": 0.5, "edge": edge, "p": 0.5 + edge / 100.0, "price": price, "n": 100,
        "home": "H", "away": "A", "selection": "home", "line": None, "book": "B",
        "cutoff": f"{date}T21:00:00Z", "tip": f"{date}T23:30:00Z", "grade": grade,
    } for i in range(games)]


def test_cold_start_holds_immature_league_off_cards_from_2027():
    """Issue #333: before 2027-01-01 a new lane's legs may place tickets
    (the record is not rewritten); from 2027-01-01 a league under 100
    graded prior legs is held off every card and named on the record,
    while a mature league keeps its seat."""
    pool = {
        # Mature league builds its prior on 2026-12-30 (150 graded legs).
        "2026-12-30": _dated_pool("2026-12-30", "mature_league", 150)
        + _dated_pool("2026-12-30", "new_league", 12),
        # 2026-12-31: cold-start rule not yet active -- new_league can seat.
        "2026-12-31": _dated_pool("2026-12-31", "new_league", 2, grade=None),
        # 2027-01-02: new_league prior is 12 graded legs (< 100) -> held off;
        # mature_league prior is 150 -> admitted.
        "2027-01-02": _dated_pool("2027-01-02", "new_league", 2, grade=None)
        + _dated_pool("2027-01-02", "mature_league", 2, grade=None),
    }
    record = walk_forward(pool, Rule())
    by_date = {row["date"]: row for row in record}
    # Pre-adoption date: no hold, and the new league's legs did seat a ticket.
    assert by_date["2026-12-31"]["cold_start"] == {}
    seated = {
        leg["league"]
        for card in by_date["2026-12-31"]["cards"].values()
        for ticket in card["tickets"]
        for leg in ticket["legs"]
    }
    assert seated == {"new_league"}
    # Post-adoption: new_league held and named; mature_league still seats.
    held = by_date["2027-01-02"]["cold_start"]
    assert held == {"new_league": 12}
    seated = {
        leg["league"]
        for card in by_date["2027-01-02"]["cards"].values()
        for ticket in card["tickets"]
        for leg in ticket["legs"]
    }
    assert seated == {"mature_league"}
    # The card names the hold instead of dropping the lane silently.
    text = render(record, Rule())
    assert "COLD START lanes held off the cards until mature (issue #333): new_league (12/100 graded prior legs)" in text
