"""A settled pick carries the closing price of its own book market beside its grade.

ESPN's scoreboard keeps each book's closing price on a game after tip. The scan
already stores that read as a ``pre_match=False`` snapshot next to the frozen
pre-match one; it just never left the warehouse. The close is matched on the
row's provider, book, market and period, the latest read wins, and it is only a
*price* when it sits on the pick's own line -- a close at another number is a
line move and is named as such.
"""

from __future__ import annotations

import pytest

from ingestion.models import BookSnapshot, Game, GameStatus, League, Market, Period
from ingestion.providers.espn import fetch_recent_results

from forecasting.operator import _render_picks, _set_close

TIP = "2026-12-05T01:00:00Z"


def _snap(**overrides) -> BookSnapshot:
    base = dict(
        game_id="g1",
        provider="espn",
        book="DraftKings",
        market=Market.MONEYLINE,
        period=Period.FULL_GAME,
        observed_utc="2026-12-05T03:00:00Z",
        line=None,
        pre_match=False,
        home_price_decimal=1.80,
        away_price_decimal=2.00,
    )
    base.update(overrides)
    return BookSnapshot(**base)


def _game() -> Game:
    return Game(
        game_id="g1",
        league=League.NBA,
        season="2026",
        home_team_id="1",
        away_team_id="2",
        home_name="Home",
        away_name="Away",
        scheduled_utc=TIP,
        status=GameStatus.FINAL,
    )


def _row(**overrides) -> dict:
    row = {
        "game_id": "g1",
        "league": "NBA",
        "scheduled_utc": TIP,
        "home": "Home",
        "away": "Away",
        "market": "moneyline",
        "period": "full_game",
        "selection": "home",
        "line": None,
        "model": "provider:espn",
        "model_version": "v1",
        "pick_id": "p1",
        "raw_probability": 0.55,
        "price_evidence": "NAMED_BOOK_PRICE",
        "eligibility": {"acca_eligible": True, "reasons": []},
        "calibration": {"status": "ok", "n": 300},
        "book": {"provider": "espn", "book": "DraftKings", "selected_decimal_price": 1.91},
        "grade_status": "win",
        "lifecycle_status": "SETTLED",
    }
    row.update(overrides)
    return row


def test_settled_row_takes_the_latest_closing_read_of_its_own_book():
    closes = {
        "g1": [
            _snap(observed_utc="2026-12-05T00:30:00Z", pre_match=True, home_price_decimal=1.95),
            _snap(observed_utc="2026-12-05T03:00:00Z", home_price_decimal=1.85),
            _snap(observed_utc="2026-12-05T05:00:00Z", home_price_decimal=1.80),
        ]
    }
    row = _row()
    _set_close(row, closes)
    assert row["close"] == {
        "provider": "espn",
        "book": "DraftKings",
        "observed_utc": "2026-12-05T05:00:00Z",
        "line": None,
        "selected_decimal_price": 1.80,
        "opposite_decimal_price": 2.00,
        "same_line": True,
        "source": "post_match",
    }


def test_a_pending_row_has_no_close_and_another_books_read_is_not_ours():
    pending = _row(grade_status="pending", lifecycle_status="FROZEN")
    _set_close(pending, {"g1": [_snap()]})
    assert "close" not in pending

    settled = _row()
    _set_close(settled, {"g1": [_snap(book="BetMGM"), _snap(provider="theoddsapi"), _snap(market=Market.SPREAD)]})
    assert "close" not in settled


def test_a_close_on_another_line_is_a_move_not_a_price_and_the_side_maps_by_selection():
    closes = {"g1": [_snap(market=Market.SPREAD, line=-2.5, home_price_decimal=1.90, away_price_decimal=1.92)]}
    row = _row(market="spread", selection="away", line=-1.5, book={"provider": "espn", "book": "DraftKings",
                                                                 "selected_decimal_price": 1.91})
    _set_close(row, closes)
    assert row["close"]["selected_decimal_price"] == 1.92
    assert row["close"]["line"] == -2.5
    assert row["close"]["same_line"] is False

    moved_back = {"g1": [_snap(market=Market.SPREAD, line=-1.5, away_price_decimal=1.88)]}
    _set_close(row, moved_back)
    assert row["close"] == {
        "provider": "espn", "book": "DraftKings", "observed_utc": "2026-12-05T03:00:00Z",
        "line": -1.5, "selected_decimal_price": 1.88, "opposite_decimal_price": 1.80, "same_line": True,
        "source": "post_match",
    }


def test_the_card_shows_the_close_beside_the_grade():
    def card(close: dict) -> str:
        return _render_picks(
            [_row(close=close)], league="NBA", target_date="2026-12-05",
            generated_utc="2026-12-05T09:00:00Z", timezone_name="Africa/Johannesburg",
        )

    priced = card({"provider": "espn", "book": "DraftKings", "observed_utc": "2026-12-05T05:00:00Z",
                   "line": None, "selected_decimal_price": 1.8, "opposite_decimal_price": 2.05, "same_line": True})
    assert "grade=✅ WIN · close=1.800/2.050 · lifecycle=SETTLED" in priced

    # An away spread pick at +1.5 that closed at +2.5: shown pick-referenced, like the pick line.
    moved = _render_picks(
        [_row(market="spread", selection="away", line=-1.5,
              close={"provider": "espn", "book": "DraftKings", "observed_utc": "2026-12-05T05:00:00Z",
                     "line": -2.5, "selected_decimal_price": 1.92, "same_line": False})],
        league="NBA", target_date="2026-12-05", generated_utc="2026-12-05T09:00:00Z",
        timezone_name="Africa/Johannesburg",
    )
    assert "close=line-moved:+2.5 · lifecycle=SETTLED" in moved

    assert "close=" not in card({})


def test_the_rendered_close_reads_back_through_the_card_parser(tmp_path):
    """What the card prints is what the ticket parses: one token, both ends."""
    from scripts.clv_gate_report import card_badges, card_closes, card_grades

    localdata = tmp_path / "localdata" / "NBA"
    localdata.mkdir(parents=True)
    rows = [
        _row(pick_id="p1", close={"provider": "espn", "book": "DraftKings", "observed_utc": "2026-12-05T05:00:00Z",
                                  "line": None, "selected_decimal_price": 1.8, "opposite_decimal_price": 2.05, "same_line": True}),
        _row(pick_id="p2", market="spread", selection="away", line=-1.5, grade_status="loss",
             close={"provider": "espn", "book": "DraftKings", "observed_utc": "2026-12-05T05:00:00Z",
                    "line": -2.5, "selected_decimal_price": 1.92, "opposite_decimal_price": 1.9, "same_line": False}),
        _row(pick_id="p3", game_id="g2", home="Other", grade_status="pending", lifecycle_status="FROZEN"),
        _row(pick_id="p4", game_id="g3", home="Pushed", grade_status="push"),  # a void row is never printed
    ]
    card = _render_picks(rows, league="NBA", target_date="2026-12-05", generated_utc="2026-12-05T09:00:00Z",
                         timezone_name="Africa/Johannesburg")
    (localdata / "picks_2026-12-05.txt").write_text(card, encoding="utf-8")

    closes = card_closes(tmp_path / "localdata")
    assert closes[("NBA", "2026-12-05", "Home", "Away", "moneyline", "home", None)] == {
        "price": 1.8, "opposite_price": 2.05, "same_line": True, "line": None,
    }
    moved = closes[("NBA", "2026-12-05", "Home", "Away", "spread", "away", 1.5)]
    assert moved == {"price": None, "opposite_price": None, "same_line": False, "line": 2.5}
    assert ("NBA", "2026-12-05", "Other", "Away", "moneyline", "home", None) not in closes  # pending: no close, no grade
    # The cross-league card shows the badge beside the leg, read back verbatim. A push is settled on
    # the card, so it has a badge, but is no win or loss, so it carries no grade.
    assert card_badges(tmp_path / "localdata") == {
        ("NBA", "2026-12-05", "Home", "Away", "moneyline", "home", None): "✅ WIN",
        ("NBA", "2026-12-05", "Home", "Away", "spread", "away", 1.5): "❌ LOSS",
        ("NBA", "2026-12-05", "Pushed", "Away", "moneyline", "home", None): "➖ PUSH",
    }
    assert card_grades(tmp_path / "localdata") == {
        ("NBA", "2026-12-05", "Home", "Away", "moneyline", "home", None): 1.0,
        ("NBA", "2026-12-05", "Home", "Away", "spread", "away", 1.5): 0.0,
        ("NBA", "2026-12-05", "Pushed", "Away", "moneyline", "home", None): None,
    }


def test_a_finished_games_scoreboard_hands_back_its_closing_quotes(load_fixture):
    """The recheck path: a game that finished after its slate day's last tick is read once more, post.

    That read is the only one the game will get, so the closing prices on the
    payload must come back with the result, not be dropped with the odds block.
    """
    final = load_fixture("espn/scoreboard_20261105.json")  # two real NBA finals, no odds on the card
    offer = load_fixture("espn/scoreboard_rich_401909938.json")["events"][0]["competitions"][0]["odds"][0]
    final["events"][0]["competitions"][0]["odds"] = [offer]  # DraftKings: ML home +261 / away -324, total 229.5
    books: dict = {}
    finals = fetch_recent_results(
        "20261105", lambda _url: final, League.NBA, observed_utc="2026-11-05T06:00:00Z", books=books,
    )
    assert [g.game_id for g in finals] == ["401909936", "401909937"]
    assert set(books) == {"401909936"}  # only the event that carried odds
    snaps = books["401909936"]
    assert all(s.pre_match is False for s in snaps)
    assert {s.book for s in snaps} == {"DraftKings"} and {s.provider for s in snaps} == {"espn"}
    moneyline = next(s for s in snaps if s.market is Market.MONEYLINE)
    assert moneyline.home_price_decimal == pytest.approx(3.61)  # +261
    assert moneyline.away_price_decimal == pytest.approx(1 + 100 / 324)  # -324
    total = next(s for s in snaps if s.market is Market.TOTAL)
    assert total.line == 229.5 and total.over_price_decimal is not None
    # Without the out-param the function is exactly what it was.
    assert len(fetch_recent_results("20261105", lambda _url: final, League.NBA)) == 2


def test_a_settled_row_without_a_post_match_read_takes_its_last_pre_tip_quote():
    """Only two of 53 settled legs had a close by 2026-12-12.

    A provider stops publishing a book's price once the game is final, so the
    post-match read covers a handful of picks. The last read before tip is the
    conventional closing reference and stands in, labelled as such.
    """

    closes = {
        "g1": [
            _snap(observed_utc="2026-12-05T00:30:00Z", pre_match=True, home_price_decimal=1.95),
            _snap(observed_utc="2026-12-05T00:55:00Z", pre_match=True, home_price_decimal=1.88),
        ]
    }
    row = _row(
        book={
            "provider": "espn",
            "book": "DraftKings",
            "selected_decimal_price": 1.91,
            "observed_utc": "2026-12-04T23:00:00Z",
        }
    )
    _set_close(row, closes)

    assert row["close"]["observed_utc"] == "2026-12-05T00:55:00Z"
    assert row["close"]["selected_decimal_price"] == 1.88
    assert row["close"]["same_line"] is True
    assert row["close"]["source"] == "last_pre_tip"


def test_the_frozen_quote_is_never_replayed_as_a_close():
    """Replaying the freeze would report a measured zero move for every unread pick."""

    frozen = "2026-12-05T00:55:00Z"
    row = _row(
        book={
            "provider": "espn",
            "book": "DraftKings",
            "selected_decimal_price": 1.91,
            "observed_utc": frozen,
        }
    )
    _set_close(row, {"g1": [_snap(observed_utc=frozen, pre_match=True)]})

    assert "close" not in row


def test_a_post_match_read_still_wins_over_the_pre_tip_fallback():
    closes = {
        "g1": [
            _snap(observed_utc="2026-12-05T00:55:00Z", pre_match=True, home_price_decimal=1.88),
            _snap(observed_utc="2026-12-05T03:00:00Z", home_price_decimal=1.80),
        ]
    }
    row = _row(
        book={
            "provider": "espn",
            "book": "DraftKings",
            "selected_decimal_price": 1.91,
            "observed_utc": "2026-12-04T23:00:00Z",
        }
    )
    _set_close(row, closes)

    assert row["close"]["source"] == "post_match"
    assert row["close"]["selected_decimal_price"] == 1.80


def test_a_pre_match_read_after_the_tip_is_not_a_close():
    row = _row(
        book={
            "provider": "espn",
            "book": "DraftKings",
            "selected_decimal_price": 1.91,
            "observed_utc": "2026-12-04T23:00:00Z",
        }
    )
    _set_close(row, {"g1": [_snap(observed_utc="2026-12-05T04:00:00Z", pre_match=True)]})

    assert "close" not in row


def test_a_row_without_a_frozen_observation_gets_no_fallback_close():
    """Without the freeze time the code cannot prove the read is later than it."""

    row = _row()  # book carries no observed_utc
    _set_close(row, {"g1": [_snap(observed_utc="2026-12-05T00:55:00Z", pre_match=True)]})

    assert "close" not in row
