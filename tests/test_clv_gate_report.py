"""CLV gate report: the card-grade join, the realized column, and the gate."""
import json

import pytest

from scripts.clv_gate_report import _pick_line, collect_legs, summarise

CARD = """# picks
  [team_history_empirical] Home Team vs Away Team · KO 2026-12-01 01:00 SAST
      SPREAD full_game +5.5 -> AWAY · p=55.0% (raw 55.0%) @1.909 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
      TOTAL full_game 150.5 -> OVER · p=51.0% (raw 51.0%) @1.909 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED
      MONEYLINE full_game -> HOME · p=60.0% (raw 60.0%) @1.60 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=⏳ PENDING · lifecycle=FROZEN
  [team_history_empirical] Home Team vs Other Team · KO 2026-12-01 03:00 SAST
      SPREAD full_game +5.5 -> AWAY · p=55.0% (raw 55.0%) @1.909 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
"""


def _row(market, selection, line, probability, away="Away Team", bucket="ELIGIBLE_CLEAN"):
    return {
        "home": "Home Team", "away": away, "market": market, "period": "full_game",
        "selection": selection, "line": line, "calibrated_probability": probability,
        "bucket": bucket,
        "book": {"selected_decimal_price": 1.909,
                 "side_prices": {"home": 1.909, "away": 1.909, "over": 1.909, "under": 1.909}},
    }


def test_pick_line_follows_the_card_convention():
    assert _pick_line(-5.5, "spread", "away") == 5.5
    assert _pick_line(-5.5, "spread", "home") == -5.5
    assert _pick_line(150.5, "total", "under") == 150.5
    assert _pick_line(None, "moneyline", "home") is None


def test_collect_legs_joins_card_grades_by_game_market_side_and_line(tmp_path):
    localdata = tmp_path / "localdata"
    (localdata / "test_league").mkdir(parents=True)
    (localdata / "test_league" / "picks_2026-11-30.txt").write_text(CARD, encoding="utf-8")
    state = {"frozen_by_date": {"2026-11-30": {
        "game-1": {"rows": [
            _row("spread", "away", -5.5, 0.55),      # card line +5.5 -> WIN
            _row("total", "over", 151.5, 0.51),      # card line is 150.5 -> no grade
            _row("moneyline", "home", None, 0.60),   # card still pending -> no grade
        ]},
        "game-2": {"rows": [_row("spread", "away", -5.5, 0.55, away="Other Team")]},
    }}}
    (localdata / "test_league" / "pick_lifecycle_state.json").write_text(json.dumps(state))

    legs = collect_legs(localdata)
    assert sorted((leg["market"], leg["game"], leg["win"]) for leg in legs) == [
        ("moneyline", "game-1", None), ("spread", "game-1", 1.0), ("spread", "game-2", 1.0),
        ("total", "game-1", None),
    ]
    cells = {c["cell"]: c for c in summarise(legs, ("league", "market"), min_n=1, gate_pp=1.0)}
    spread = cells["test_league / spread"]
    assert (spread["n"], spread["games"], spread["n_realized"]) == (2, 2, 2)
    assert spread["mean"] == pytest.approx(5.0) and spread["realized"] == pytest.approx(50.0)
    assert spread["hit"] == 100.0 and spread["lower"] == pytest.approx(5.0) and spread["passes"]
    assert cells["test_league / total"]["n_realized"] == 0 and not cells["test_league / total"]["passes"]


def test_gate_requires_a_non_negative_realized_residual():
    def legs(wins):
        return [{"league": "L", "date": "2026-11-30", "game": f"g{i}", "market": "moneyline",
                 "model": "m", "p_market": 0.5, "clv": 5.0, "win": win} for i, win in enumerate(wins)]

    (cell,) = summarise(legs([1.0, 1.0, 0.0]), ("league", "market"), min_n=1, gate_pp=1.0)
    assert cell["passes"] and cell["lower"] >= 1.0 and cell["realized"] > 0
    (cell,) = summarise(legs([1.0, 0.0, 0.0]), ("league", "market"), min_n=1, gate_pp=1.0)
    assert cell["lower"] >= 1.0 and cell["realized"] < 0 and not cell["passes"]


def test_report_prices_movement_from_the_earliest_quote():
    """price_move_pp = implied at freeze minus implied at the earliest quote (same line); toward = share > 0."""
    leg_a = {"league": "nba", "date": "2026-12-01", "game": "g1", "market": "spread", "model": "m",
             "p_market": 0.50, "clv": 2.0, "raw": 0.52, "move": 1.5, "clv_early": 2.5, "win": None}
    leg_b = {**leg_a, "game": "g2", "move": -0.5, "clv_early": 1.0}
    cells = summarise([leg_a, leg_b], ("league", "market"), min_n=1, gate_pp=1.0)
    assert cells[0]["n_move"] == 2
    assert cells[0]["move"] == pytest.approx(0.5)
    assert cells[0]["toward"] == pytest.approx(50.0)
    assert cells[0]["clv_early"] == pytest.approx(1.75)
    assert "move" not in cells[0] or cells[0]["n_move"] >= 1


BADGED_CARD = """# picks
  [m] Home A vs Away A · KO 2026-12-01 01:00 SAST
      MONEYLINE full_game -> HOME · p=60.0% (raw 60.0%) @1.60 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED
      SPREAD full_game -3.5 -> HOME · p=58.0% (raw 58.0%) @1.95 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=➖ PUSH · lifecycle=SETTLED
  [m] Home B vs Away B · KO 2026-12-01 03:00 SAST
      MONEYLINE full_game -> HOME · p=60.0% (raw 60.0%) @1.60 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=❌ LOSS · lifecycle=SETTLED
      TOTAL full_game 150.5 -> OVER · p=51.0% (raw 51.0%) @1.909 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=⚪ VOID · lifecycle=SETTLED
      SPREAD full_game +5.5 -> AWAY · p=55.0% (raw 55.0%) @1.909 DraftKings
      bucket=ELIGIBLE_CLEAN · grade=⏳ PENDING · lifecycle=FROZEN
"""


def test_card_badges_carry_the_lane_cards_grade_verbatim_and_a_push_or_void_is_no_grade(tmp_path):
    """What the cross-league card shows beside a leg is the lane card's own badge, not a re-derivation.

    A push or a void is settled (it has a badge) but is neither a win nor a loss (no grade); a pending
    pick has neither. The lane renderer prints no void on a picks card today; should that change, the
    parser reads it rather than leaving the pick pending forever.
    """
    from scripts.clv_gate_report import card_badges, card_grades

    localdata = tmp_path / "localdata"
    (localdata / "test_league").mkdir(parents=True)
    (localdata / "test_league" / "picks_2026-12-01.txt").write_text(BADGED_CARD, encoding="utf-8")
    assert card_badges(localdata) == {
        ("test_league", "2026-12-01", "Home A", "Away A", "moneyline", "home", None): "✅ WIN",
        ("test_league", "2026-12-01", "Home A", "Away A", "spread", "home", -3.5): "➖ PUSH",
        ("test_league", "2026-12-01", "Home B", "Away B", "moneyline", "home", None): "❌ LOSS",
        ("test_league", "2026-12-01", "Home B", "Away B", "total", "over", 150.5): "⚪ VOID",
    }
    assert card_grades(localdata) == {
        ("test_league", "2026-12-01", "Home A", "Away A", "moneyline", "home", None): 1.0,
        ("test_league", "2026-12-01", "Home A", "Away A", "spread", "home", -3.5): None,
        ("test_league", "2026-12-01", "Home B", "Away B", "moneyline", "home", None): 0.0,
        ("test_league", "2026-12-01", "Home B", "Away B", "total", "over", 150.5): None,
    }


def test_a_repeat_fixture_keeps_each_dates_own_grade(tmp_path):
    """The same two teams meet again a few days later; each slate's pick settles on its own card.

    Without its date in the pick key, the two games collapse onto one key with
    opposite grades, the parser reads the repeat cards as contradictory and
    drops the pick, and the cross-league card can never settle that leg: on
    2026-12-12 it printed a pending mark on a single that had already lost.
    """
    from scripts.clv_gate_report import card_grades

    localdata = tmp_path / "localdata"
    (localdata / "test_league").mkdir(parents=True)

    def card(date, badge):
        return ("# picks\n"
                f"  [m] Home A vs Away A · KO {date} 01:00 SAST\n"
                "      MONEYLINE full_game -> HOME · p=60.0% (raw 60.0%) @1.60 DraftKings\n"
                f"      bucket=ELIGIBLE_CLEAN · grade={badge} · lifecycle=SETTLED\n")

    (localdata / "test_league" / "picks_2026-12-10.txt").write_text(card("2026-12-10", "✅ WIN"), encoding="utf-8")
    (localdata / "test_league" / "picks_2026-12-12.txt").write_text(card("2026-12-12", "❌ LOSS"), encoding="utf-8")

    assert card_grades(localdata) == {
        ("test_league", "2026-12-10", "Home A", "Away A", "moneyline", "home", None): 1.0,
        ("test_league", "2026-12-12", "Home A", "Away A", "moneyline", "home", None): 0.0,
    }


def test_collect_legs_reads_only_eligible_rows_not_the_book_x_model_fanout(tmp_path):
    """One game can wear many frozen rows: two model variants priced at multiple
    books, all sharing one card grade. The gate must see only the rows the card
    could actually bet (ELIGIBLE_CLEAN full-game), so a cell cannot clear the
    n floor while a handful of games supply the legs. Fixture mirrors the
    observed CBA anatomy: 8 rows per game -- 1 eligible + 7 ineligible
    (SKIPPED_INELIGIBLE / WATCHLIST_NO_ODDS) -- with the same (game, market,
    selection) key.
    """
    localdata = tmp_path / "localdata"
    (localdata / "cba_like").mkdir(parents=True)
    (localdata / "cba_like" / "picks_2026-12-06.txt").write_text(CARD, encoding="utf-8")
    rows = []
    buckets = (["ELIGIBLE_CLEAN"]
               + ["SKIPPED_INELIGIBLE"] * 6 + ["WATCHLIST_NO_ODDS"])
    for i, bucket in enumerate(buckets):
        row = _row("spread", "away", -5.5, 0.55)
        row["bucket"] = bucket
        row["model"] = "team_history_empirical" if i % 2 else "provider:history_model"
        rows.append(row)
    state = {"frozen_by_date": {"2026-12-06": {
        "game-1": {"rows": rows},
        "game-2": {"rows": [dict(r, **{"bucket": "ELIGIBLE_CLEAN"})
                            for r in [_row("spread", "away", -5.5, 0.55, away="Other Team")]]},
    }}}
    (localdata / "cba_like" / "pick_lifecycle_state.json").write_text(json.dumps(state))

    legs = collect_legs(localdata)
    # 8 frozen rows exist for game-1 but only its eligible row counts
    assert {leg["game"] for leg in legs} == {"game-1", "game-2"}
    assert sum(1 for leg in legs if leg["game"] == "game-1") == 1
    cells = {c["cell"]: c for c in summarise(legs, ("league", "market"), min_n=1, gate_pp=1.0)}
    spread = cells["cba_like / spread"]
    assert (spread["n"], spread["games"]) == (2, 2)
