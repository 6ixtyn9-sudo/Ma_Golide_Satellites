from __future__ import annotations

import json
from datetime import time
from pathlib import Path

import pytest

from forecasting.operator import (
    _audit_market_selection,
    _forecast_from_row,
    _load_state,
    _pick_row,
    _render_empty_ticket_scan,
    load_settled_pick_history,
    _selection_label,
    opposite_quote,
    publish_operator_reports,
)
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
)

DATE = "2026-11-07"
# The universe reference "before the fixture window" clock. Fixtures tip at
# 20:00Z, so the window now opens at 18:00Z (tip minus 120) and this sits
# comfortably ahead of it.
AS_OF = "2026-11-07T17:00:00Z"
# Every dated card freezes at 12:00 SAST (10:00Z). Fixture-level draft evidence
# remains independently frozen at each fixture's 120-minute pre-tip point.
TICKET_DECISION_AS_OF = "2026-11-07T10:00:00Z"
FIXTURE_FREEZE_AS_OF = "2026-11-07T18:00:00Z"


class Store:
    def __init__(self, games, books=None):
        self.games = list(games)
        self.books = books or {}

    def list_games(self, league=None):
        return [game for game in self.games if game.league is league]

    def get_book_snapshots(self, game_id):
        return list(self.books.get(game_id, []))  # warehouse quotes, closing ones included


def game(
    number: int,
    *,
    league=League.NBA,
    home_score=None,
    away_score=None,
    total=None,
    game_id=None,
    scheduled_utc=None,
    status=None,
):
    if total is not None:
        home_score = total / 2
        away_score = total / 2
    scheduled = home_score is None and away_score is None
    actual = None
    if home_score is not None:
        actual = ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=[home_score / 4] * 4,
            away_quarters=[away_score / 4] * 4,
            home_final=home_score,
            away_final=away_score,
        )
    return Game(
        game_id=game_id or f"game-{number}",
        league=league,
        season="2026-27",
        home_team_id=f"home-{number}",
        away_team_id=f"away-{number}",
        home_name=f"Home {number}",
        away_name=f"Away {number}",
        scheduled_utc=scheduled_utc or f"2026-11-{6 + number:02d}T20:00:00Z",
        status=status or (GameStatus.SCHEDULED if scheduled else GameStatus.FINAL),
        actual=actual,
    )


def forecast(
    number: int,
    *,
    market="moneyline",
    selection="home",
    price=1.8,
    eligible=True,
    reasons=None,
    calibration_n=40,
):
    if reasons is None:
        reasons = [] if eligible else ["below_calibrated_probability_floor"]
    book = None
    if price is not None:
        book = {
            "provider": "test-books",
            "book": "Test Book",
            "observed_utc": "2026-11-07T17:00:00Z",
            "source_modified_utc": None,
            "pre_match": True,
            "main_line": True,
            "frozen": False,
            "selected_decimal_price": price,
            "selected_bookmaker_implied_probability": 1 / price,
            "bookmaker_bid_ask_probability_sum": None,
            "vig": None,
        }
    line = 200.0 if market == "total" else None
    return {
        "forecast_id": f"forecast-{number}-{market}-{selection}",
        "game_id": f"game-{number}",
        "league": "NBA",
        "scheduled_utc": f"2026-11-{6 + number:02d}T20:00:00Z",
        "home": f"Home {number}",
        "away": f"Away {number}",
        "market": market,
        "period": "full_game",
        "selection": selection,
        "line": line,
        "raw_probability": 0.60,
        "calibrated_probability": 0.62,
        "alternative_probabilities": {"away": 0.40} if market == "moneyline" else {"over": 0.40},
        "push_probability": 0.0 if market == "moneyline" else 0.02,
        "expected_margin": 4.0 if market == "moneyline" else None,
        "expected_total": None if market == "moneyline" else 200.0,
        "model": "provider-history",
        "model_version": "test-model",
        "training_games": 30,
        "residual_games": 30,
        "book": book,
        "prediction": {
            "provider": "history",
            "observed_utc": AS_OF,
            "frozen": False,
            "model": "provider-history",
            "model_version": "test-model",
        },
        "role": "basketball_native",
        "outcome": None,
        "calibration": {
            "status": "calibrated" if calibration_n >= 30 else "provisional",
            "n": calibration_n,
            "sufficient_for_accas": calibration_n >= 30,
        },
        "eligibility": {
            "acca_eligible": eligible,
            "reasons": reasons,
            "evidence_state": "current_pre_tip_unfrozen",
        },
    }


def with_quote_evidence(row, side_prices, **book_overrides):
    selected_price = (row.get("book") or {}).get("selected_decimal_price")
    book = {
        "provider": "espn",
        "book": "Test Book",
        "observed_utc": "2026-11-07T17:00:00Z",
        "source_modified_utc": None,
        "pre_match": True,
        "main_line": True,
        "frozen": False,
        "game_id": row["game_id"],
        "market": row["market"],
        "period": row["period"],
        "line": row["line"],
        "selected_decimal_price": selected_price,
        "side_prices": side_prices,
    }
    book.update(book_overrides)
    return {**row, "book": book}


def acca(rows, *, acca_id="acca-original"):
    joint = 0.62 ** len(rows)
    odds = 1.8 ** len(rows)
    return {
        "acca_id": acca_id,
        "rank": 1,
        "legs": rows,
        "leg_count": len(rows),
        "estimated_joint_win_probability": joint,
        "combined_decimal_odds": odds,
        "bookmaker_implied_probability": 1 / odds,
        "estimated_ev_per_unit": joint * odds - 1,
    }


def report(rows, tickets=None):
    return {"forecasts": rows, "accas": {"results": tickets or []}}


def publish(
    tmp_path,
    store,
    market_report,
    run_id="run-1",
    *,
    target_date=DATE,
    generated_utc=TICKET_DECISION_AS_OF,
):
    return publish_operator_reports(
        store,
        League.NBA,
        market_report,
        tmp_path,
        target_date=target_date,
        generated_utc=generated_utc,
        run_id=run_id,
    )


def seed_historical_success_picks(tmp_path, market, *, wins, losses):
    """Persist settled, no-price history to exercise the win-rate gate."""
    rows = []
    games = []
    selection = "home" if market == "moneyline" else "under"
    for index in range(wins + losses):
        outcome = "win" if index < wins else "loss"
        game_id = f"history-{market}-{index}"
        scheduled_utc = f"2026-10-30T{index:02d}:00:00Z"
        forecast_row = forecast(
            1000 + index,
            market=market,
            selection=selection,
            price=None,
            eligible=False,
            reasons=["no_exact_bookmaker_market"],
            calibration_n=40,
        )
        forecast_row["game_id"] = game_id
        forecast_row["forecast_id"] = f"history-forecast-{market}-{index}"
        forecast_row["scheduled_utc"] = scheduled_utc
        forecast_row["prediction"]["observed_utc"] = "2026-10-29T12:00:00Z"
        history_row = _pick_row(forecast_row, "2026-10-30")
        rows.append(history_row)
        if index == 0:
            # A second book observation is still one historical wager decision.
            duplicate = {
                **history_row,
                "forecast_id": f"history-forecast-{market}-{index}-other-book",
                "pick_id": f"history-forecast-{market}-{index}-other-book",
                "book": {
                    "provider": "history-books",
                    "book": "Second Book",
                    "observed_utc": "2026-10-29T11:00:00Z",
                    "source_modified_utc": None,
                    "pre_match": True,
                    "main_line": True,
                    "frozen": False,
                    "game_id": game_id,
                    "market": market,
                    "period": "full_game",
                    "line": 200.0 if market == "total" else None,
                    "selected_decimal_price": None,
                    "side_prices": {selection: None},
                },
            }
            rows.append(duplicate)

        if market == "moneyline":
            home_score, away_score = (110, 100) if outcome == "win" else (100, 110)
        else:
            home_score, away_score = (90, 95) if outcome == "win" else (105, 110)
        games.append(
            game(
                1000 + index,
                home_score=home_score,
                away_score=away_score,
                game_id=game_id,
                scheduled_utc=scheduled_utc,
            )
        )

    ledger = tmp_path / "picks_2026-10-30.json"
    existing = json.loads(ledger.read_text()) if ledger.exists() else []
    ledger.write_text(json.dumps([*existing, *rows], indent=2) + "\n")
    return games


def test_load_state_compacts_duplicate_scan_rows_but_preserves_ticket_locks(tmp_path):
    state_path = tmp_path / "auto_tickets_state.json"
    lock = {"decision_id": "immutable-id", "withdrawn": False}
    state_path.write_text(
        json.dumps(
            {
                "schema_version": "magolide.paper_ticket_state",
                "frozen_by_date": {DATE: lock},
                "scans": [
                    {
                        "unpriced_audit": {
                            "count": 1,
                            "candidate_records": [{"candidate_id": "large-duplicate"}],
                            "forecast_ids": ["large-duplicate"],
                        },
                        "candidate_funnel": {
                            "scan_rows": 1,
                            "paper_pick_filter": {
                                "candidate_pick_count": 1,
                                "candidate_band_details": {"large-duplicate": {"x": 1}},
                                "bands": [{"x": 1}],
                            },
                        },
                    }
                ],
            }
        )
    )

    state = _load_state(tmp_path)

    assert state["frozen_by_date"][DATE] == lock
    assert state["scans"][0]["unpriced_audit"] == {"count": 1}
    assert state["scans"][0]["candidate_funnel"]["scan_rows"] == 1
    assert state["scans"][0]["candidate_funnel"]["paper_pick_filter"] == {
        "candidate_pick_count": 1
    }


def test_book_side_prices_survive_forecast_serialization_and_row_rehydration():
    snapshot = BookSnapshot(
        game_id="game-1",
        provider="espn",
        book="Test Book",
        market=Market.SPREAD,
        period=Period.FULL_GAME,
        observed_utc="2026-11-07T17:00:00Z",
        line=4.5,
        home_price_decimal=None,
        away_price_decimal=2.25,
    )
    forecast_row = Forecast(
        game_id="game-1",
        league="NBA",
        scheduled_utc="2026-11-07T20:00:00Z",
        home_name="Home 1",
        away_name="Away 1",
        market=Market.SPREAD.value,
        period=Period.FULL_GAME.value,
        selection="home",
        raw_probability=0.6,
        alternative_probabilities={"home": 0.6, "away": 0.4},
        source="test-model",
        line=4.5,
        calibration_version="model-config-a",
        prediction_provider="provider-a",
        prediction_observed_utc="2026-11-07T17:00:00Z",
        prediction_model="bpi-model",
        prediction_model_version="bpi-42",
        prediction_produced_by="ESPN BPI",
        shadow_calibration={
            "challenger_version": "recency-test",
            "status": "provisional",
            "n": 12,
            "weighted_n": 8.5,
            "ess": 10.0,
            "adjustment": 0.01,
            "champion_probability": 0.61,
            "champion_status": "provisional",
            "champion_n": 5,
            "champion_adjustment": -0.03,
            "probability": 0.62,
        },
        book=BookEvidence.from_snapshot(snapshot, frozen=False),
    ).to_dict()

    serialized_book = forecast_row["book"]
    assert serialized_book["selected_decimal_price"] is None
    assert serialized_book["side_prices"] == {
        "home": None,
        "away": 2.25,
        "draw": None,
        "over": None,
        "under": None,
    }
    assert serialized_book["game_id"] == "game-1"
    assert serialized_book["market"] == "spread"
    assert serialized_book["period"] == "full_game"
    assert serialized_book["line"] == 4.5

    rehydrated = _forecast_from_row(forecast_row)
    assert rehydrated.calibration_version == "model-config-a"
    assert rehydrated.forecast_id == forecast_row["forecast_id"]
    assert rehydrated.prediction_model == "bpi-model"
    assert rehydrated.prediction_model_version == "bpi-42"
    assert rehydrated.prediction_produced_by == "ESPN BPI"
    assert rehydrated.shadow_calibration["challenger_version"] == "recency-test"
    assert rehydrated.shadow_calibration["ess"] == 10.0
    assert rehydrated.shadow_calibration["champion_probability"] == 0.61
    assert rehydrated.shadow_calibration == {
        "challenger_version": "recency-test",
        "status": "provisional",
        "n": 12,
        "weighted_n": 8.5,
        "ess": 10.0,
        "adjustment": 0.01,
        "probability": 0.62,
        "champion_probability": 0.61,
        "champion_status": "provisional",
        "champion_n": 5,
        "champion_adjustment": -0.03,
    }
    assert rehydrated.book is not None
    assert rehydrated.book.prices == serialized_book["side_prices"]
    assert rehydrated.decimal_price is None
    assert rehydrated.opposite_decimal_price == 2.25
    assert opposite_quote(forecast_row) == (2.25, None)


@pytest.mark.parametrize(
    ("scope_key", "scope_value"),
    [
        ("game_id", "another-game"),
        ("market", "total"),
        ("period", "H1"),
        ("line", 5.5),
    ],
)
def test_opposite_quote_rejects_mismatched_quote_scope(scope_key, scope_value):
    row = forecast(1, market="spread", price=None)
    row["line"] = 4.5
    quote = with_quote_evidence(
        row,
        {"home": None, "away": 2.2, "draw": None, "over": None, "under": None},
        **{scope_key: scope_value},
    )
    assert opposite_quote(quote) == (None, "opposite_quote_scope_mismatch")


def test_opposite_quote_does_not_reuse_selected_price_or_accept_invalid_context():
    inconsistent = with_quote_evidence(
        forecast(1, price=1.8),
        {"home": 1.75, "away": 2.2, "draw": None, "over": None, "under": None},
    )
    assert opposite_quote(inconsistent) == (None, "selected_quote_inconsistent")

    one_sided = with_quote_evidence(
        forecast(1, price=1.8),
        {"home": 1.8, "away": None, "draw": None, "over": None, "under": None},
    )
    assert opposite_quote(one_sided) == (None, "opposite_quote_missing_in_payload")

    no_total_line = forecast(1, market="total", selection="over", price=None)
    no_total_line["line"] = None
    no_total_line = with_quote_evidence(
        no_total_line,
        {"home": None, "away": None, "draw": None, "over": 1.8, "under": 2.2},
    )
    assert opposite_quote(no_total_line) == (None, "market_line_missing")

    post_tip = with_quote_evidence(
        forecast(1, price=None),
        {"home": None, "away": 2.2, "draw": None, "over": None, "under": None},
        observed_utc="2026-11-07T20:00:00Z",
    )
    assert opposite_quote(post_tip) == (None, "not_pre_tip")


def test_opposite_quote_excludes_non_full_game_or_three_way_moneylines():
    first_half = forecast(1, price=None)
    first_half["period"] = "H1"
    first_half = with_quote_evidence(
        first_half,
        {"home": 1.8, "away": 2.2, "draw": None, "over": None, "under": None},
    )
    assert opposite_quote(first_half) == (None, "market_has_no_single_opposite_side")

    three_way = with_quote_evidence(
        forecast(1, price=None),
        {"home": 1.8, "away": 2.2, "draw": 25.0, "over": None, "under": None},
    )
    assert opposite_quote(three_way) == (None, "market_has_no_single_opposite_side")


def test_ticket_is_frozen_empty_scans_do_not_cancel_and_known_leg_loss_settles(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    games = [game(number) for number in (1, 2, 3)]
    store = Store(games)
    first = publish(tmp_path, store, report(rows, [acca(rows)]))
    receipt_path = Path(first["ticket_receipt"])
    frozen_bytes = receipt_path.read_bytes()
    performance = json.loads(Path(first["performance"]).read_text())
    assert performance["paper_bank_units"] == 100.0
    assert performance["paper_committed_units"] == 1.0
    assert performance["pending_accas"] == 1
    assert performance["awaiting_game_legs"] == 3
    assert performance["result_unresolvable_legs"] == 0
    assert performance["unresolved_result_legs"] == 3
    day = performance["history"][0]
    position = day["positions"][0]
    assert day["awaiting_game_legs"] == 3
    assert day["result_unresolvable_legs"] == 0
    assert day["unresolved_result_legs"] == 3
    assert position["awaiting_game_legs"] == 3
    assert position["result_unresolvable_legs"] == 0
    assert all(
        leg["result_resolution_status"] == "awaiting_game"
        for leg in position["legs"]
    )
    performance_text = Path(first["performance_text"]).read_text()
    pending_day_line = next(
        line for line in performance_text.splitlines() if line.startswith("  2026-11-07")
    )
    assert "pending 1.000" in pending_day_line
    assert not any(icon in pending_day_line for icon in ("✅", "❌", "➖"))
    ticket_text = Path(first["ticket_text"]).read_text()
    assert "DECISION FROZEN AT 12:00" in ticket_text
    assert "displayed grades refresh when reconciled results arrive" in ticket_text
    assert "TIP-OFF" in ticket_text
    assert "KICKOFF" not in ticket_text

    # A later empty scan and a different candidate set cannot rotate the slip.
    publish(tmp_path, store, report(rows), run_id="empty-scan")
    publish(
        tmp_path,
        store,
        report(rows, [acca(rows, acca_id="acca-rotated")]),
        run_id="later-scan",
    )
    assert receipt_path.read_bytes() == frozen_bytes
    assert json.loads(receipt_path.read_text())["decision_id"] == "run-1"

    # One known losing leg settles the whole acca even with two unresolved legs.
    games[0] = game(1, home_score=90, away_score=100)
    store.games = games
    publish(tmp_path, store, report(rows), run_id="grading-scan")
    performance = json.loads(Path(first["performance"]).read_text())
    assert performance["losses"] == 1
    assert performance["pending_accas"] == 0
    assert performance["awaiting_game_legs"] == 2
    assert performance["result_unresolvable_legs"] == 0
    assert performance["unresolved_result_legs"] == 2
    assert performance["profit_units"] == -1.0
    assert performance["paper_bank_units"] == 99.0
    ticket_text = Path(first["ticket_text"]).read_text()
    assert "[PAPER 3-LEG ACCA #1]" in ticket_text
    assert "LOSS" in ticket_text
    assert receipt_path.read_bytes() == frozen_bytes

    # Missing immutable financial evidence fails closed; it never triggers a rebuild.
    receipt_path.unlink()
    with pytest.raises(FileNotFoundError, match="refusing to rotate"):
        publish(tmp_path, store, report(rows), run_id="missing-receipt")


def test_ticket_waits_for_the_pre_tip_decision_window_and_uses_later_price(tmp_path):
    early_rows = [forecast(number) for number in (1, 2, 3)]
    early = publish(
        tmp_path,
        Store([game(number) for number in (1, 2, 3)]),
        report(early_rows, [acca(early_rows)]),
        run_id="before-decision-window",
        generated_utc="2026-11-07T09:30:00Z",
    )

    assert early["ticket_receipt"] is None
    assert early["ticket_decision"]["status"] == "pending_cutoff"
    assert early["ticket_decision"]["policy"] == "1200_sast_or_first_slate_tip_minus_120_minutes"
    assert early["ticket_decision"]["publication_local_time"] == "12:00"
    assert early["ticket_decision"]["planned_cutoff_utc"] == "2026-11-07T10:00:00Z"
    assert json.loads(Path(early["ticket_state"]).read_text())["frozen_by_date"] == {}
    assert "Ticket decision pending" in Path(early["ticket_text"]).read_text()

    later_rows = [forecast(number, price=1.95) for number in (1, 2, 3)]
    frozen = publish(
        tmp_path,
        Store([game(number) for number in (1, 2, 3)]),
        report(later_rows, [acca(later_rows, acca_id="later-priced-candidate")]),
        run_id="at-decision-window",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    receipt = json.loads(Path(frozen["ticket_receipt"]).read_text())
    assert receipt["decision_id"] == "at-decision-window"
    assert receipt["ticket_decision"]["status"] == "due"
    assert receipt["ticket_decision"]["candidate_tickets_pre_tip"] == 1
    assert receipt["accas"][0]["legs"][0]["book"]["selected_decimal_price"] == 1.95


def test_a_game_that_already_tipped_does_not_close_the_rest_of_the_date(tmp_path):
    """One finished fixture must not speak for the ones still ahead of it.

    Measured failure, 2026-11-25: an 07:30 SAST NCAA_M game had already tipped
    when the 09:11 SAST scan generated its card, so ``earliest_tip`` sat in the
    past, the date was frozen ``missed_pre_tip_window``, and the 117 games that
    actually carried picks -- all tipping 17:00-22:00 SAST -- could never become
    a ticket. The slate-level gate only has to know whether any of the date is
    still ahead; a started leg is refused where legs are chosen.
    """

    played = game(0, scheduled_utc="2026-11-07T05:30:00Z")
    store = Store([played, game(1), game(2), game(3)])
    rows = [forecast(number) for number in (1, 2, 3)]

    published = publish(
        tmp_path,
        store,
        report(rows, [acca(rows)]),
        run_id="early-game-already-tipped",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    decision = published["ticket_decision"]
    assert decision["status"] == "due"
    # The binding tip is the earliest one still ahead, not the finished game.
    assert decision["earliest_slate_tip_utc"] == "2026-11-07T20:00:00Z"
    assert decision["planned_cutoff_utc"] == "2026-11-07T10:00:00Z"
    assert published["ticket_receipt"] is not None


def test_every_fixture_on_the_date_having_tipped_is_still_a_miss(tmp_path):
    """The guard the promotion of 2026-11-25 kept: no fresh position on a dead slate."""

    store = Store([game(number, scheduled_utc="2026-11-07T05:30:00Z") for number in (1, 2, 3)])
    rows = [forecast(number) for number in (1, 2, 3)]

    published = publish(
        tmp_path,
        store,
        report(rows, [acca(rows)]),
        run_id="whole-date-already-tipped",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    assert published["ticket_receipt"] is None
    assert published["ticket_decision"]["status"] == "missed_pre_tip_window"
    frozen = json.loads(Path(published["ticket_state"]).read_text())["frozen_by_date"][DATE]
    assert frozen["no_bet"] is True
    assert frozen["lock_source"] == "inline_state_no_bet"


def _named_price_draft_rows():
    rows = []
    for number in (1, 2, 3):
        row = forecast(
            number,
            eligible=False,
            reasons=["insufficient_walk_forward_samples"],
            calibration_n=8,
        )
        row = with_quote_evidence(
            row,
            {"home": 1.8, "away": 2.0, "draw": None, "over": None, "under": None},
            price_provenance="named_book",
            source_permission="unresolved",
            operational_validation="unverified",
            ticket_price_eligible=True,
        )
        rows.append(row)
    return rows


def test_pre_cutoff_dated_card_is_the_only_named_price_draft_surface(tmp_path):
    rows = _named_price_draft_rows()

    result = publish(
        tmp_path,
        Store([game(number) for number in (1, 2, 3)]),
        report(rows),
        generated_utc="2026-11-07T06:30:00Z",
        run_id="morning-draft",
    )

    card = Path(result["ticket_text"]).read_text()
    assert "MA GOLIDE PAPER TICKETS — NBA 2026-11-07" in card
    assert "PRE-CUTOFF NAMED-PRICE DRAFT SLIPS — DRAFT ONLY / PRE-CUTOFF" in card
    assert "DRAFT ONLY: no paper stake, ticket receipt, settlement grade" in card
    assert "[DRAFT 2-LEG SLIP #1]" in card
    assert "[NAMED-BOOK PRICE]" in card
    assert "insufficient_walk_forward_samples" in card
    assert "price_source_permission_unresolved" not in card
    assert "price_operational_validation_incomplete" not in card
    assert "ticket_preview" not in result
    assert not list(tmp_path.glob("auto_tickets_*_preview.txt"))
    assert result["ticket_receipt"] is None
    assert json.loads(Path(result["ticket_state"]).read_text())["frozen_by_date"] == {}


def test_no_draft_content_is_promoted_to_a_terminal_no_bet_card(tmp_path):
    rows = _named_price_draft_rows()
    games = Store([game(number) for number in (1, 2, 3)])
    early = publish(
        tmp_path,
        games,
        report(rows),
        generated_utc="2026-11-07T06:30:00Z",
        run_id="pre-cutoff-draft",
    )
    assert "[NAMED-BOOK PRICE]" in Path(early["ticket_text"]).read_text()

    terminal = publish(
        tmp_path,
        games,
        report(rows),
        run_id="no-qualifying-ticket-at-cutoff",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    card = Path(terminal["ticket_text"]).read_text()
    assert terminal["no_bet_decision"] is not None
    assert terminal["ticket_receipt"] is None
    assert "closed by an immutable no-bet decision" in card
    assert "PRE-CUTOFF NAMED-PRICE DRAFT SLIPS" not in card
    assert "[NAMED-BOOK PRICE]" not in card
    assert "[DRAFT" not in card
    assert not list(tmp_path.glob("auto_tickets_*_preview.txt"))


def test_strict_receipt_card_never_carries_draft_content(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    blocked = _named_price_draft_rows()
    games = Store([game(number) for number in (1, 2, 3)])
    early = publish(
        tmp_path,
        games,
        report(blocked),
        generated_utc="2026-11-07T06:30:00Z",
        run_id="pre-cutoff-draft",
    )
    assert "[NAMED-BOOK PRICE]" in Path(early["ticket_text"]).read_text()

    frozen = publish(
        tmp_path,
        games,
        report(rows, [acca(rows, acca_id="strict-at-cutoff")]),
        run_id="at-decision-window",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    receipt = json.loads(Path(frozen["ticket_receipt"]).read_text())
    assert receipt["decision_id"] == "at-decision-window"
    card = Path(frozen["ticket_text"]).read_text()
    assert "PRE-CUTOFF NAMED-PRICE DRAFT SLIPS" not in card
    assert "[NAMED-BOOK PRICE]" not in card
    assert "[DRAFT" not in card
    assert not list(tmp_path.glob("auto_tickets_*_preview.txt"))


@pytest.mark.parametrize("league", list(League))
def test_fixture_pick_freeze_contract_is_global_for_every_supported_league(tmp_path, league):
    row = forecast(1)
    row["league"] = league.value
    fixture = game(1, league=league, scheduled_utc="2026-11-07T20:00:00Z")

    result = publish_operator_reports(
        Store([fixture]),
        league,
        report([row]),
        tmp_path / league.value.lower(),
        target_date=DATE,
        generated_utc=FIXTURE_FREEZE_AS_OF,
        run_id=f"{league.value.lower()}-fixture-freeze",
    )

    lifecycle_state = json.loads(Path(result["pick_lifecycle_state"]).read_text())
    freeze = lifecycle_state["frozen_by_date"][DATE][fixture.game_id]
    assert freeze["league"] == league.value
    assert freeze["game_id"] == fixture.game_id
    assert freeze["decision_cutoff_utc"] == FIXTURE_FREEZE_AS_OF
    assert freeze["rows"][0]["book"]["selected_decimal_price"] == 1.8
    assert not list((tmp_path / league.value.lower()).glob("pick_freeze_*.json"))
    assert result["pick_freezes"] == 1


def test_per_fixture_pick_lifecycle_publishes_drafts_freezes_once_and_settles(tmp_path):
    draft_rows = [forecast(1), forecast(2)]
    draft_rows[1]["scheduled_utc"] = "2026-11-07T23:00:00Z"
    games = Store(
        [
            game(1, scheduled_utc="2026-11-07T20:00:00Z"),
            game(2, scheduled_utc="2026-11-07T23:00:00Z"),
        ]
    )

    draft = publish(
        tmp_path,
        games,
        report(draft_rows),
        run_id="draft-before-cutoff",
        generated_utc="2026-11-07T17:00:00Z",
    )
    assert draft["pick_freezes"] == 0
    draft_lifecycle = json.loads(Path(draft["pick_lifecycle"]).read_text())
    assert {row["lifecycle_status"] for row in draft_lifecycle["rows"]} == {"DRAFT"}

    freeze_rows = [forecast(1, price=1.95), forecast(2)]
    freeze_rows[1]["scheduled_utc"] = "2026-11-07T23:00:00Z"
    frozen = publish(
        tmp_path,
        games,
        report(freeze_rows),
        run_id="fixture-one-cutoff",
        generated_utc="2026-11-07T19:00:00Z",
    )
    frozen_state = json.loads(Path(frozen["pick_lifecycle_state"]).read_text())
    frozen_evidence = frozen_state["frozen_by_date"][DATE]["game-1"]
    frozen_bytes = json.dumps(frozen_evidence, sort_keys=True).encode()
    assert not list(tmp_path.glob("pick_freeze_2026-11-07_*.json"))
    assert frozen_evidence["game_id"] == "game-1"
    assert frozen_evidence["rows"][0]["book"]["selected_decimal_price"] == 1.95
    assert frozen["pick_freezes"] == 1

    changed_rows = [forecast(1, price=2.10), forecast(2)]
    changed_rows[1]["scheduled_utc"] = "2026-11-07T23:00:00Z"
    publish(
        tmp_path,
        games,
        report(changed_rows),
        run_id="later-draft-must-not-rewrite-fixture-one",
        generated_utc="2026-11-07T19:30:00Z",
    )
    later_state = json.loads((tmp_path / "pick_lifecycle_state.json").read_text())
    assert json.dumps(
        later_state["frozen_by_date"][DATE]["game-1"], sort_keys=True
    ).encode() == frozen_bytes
    archived_after_freeze = json.loads((tmp_path / "picks_2026-11-07.json").read_text())
    fixture_one_prices = {
        row["book"]["selected_decimal_price"]
        for row in archived_after_freeze
        if row["game_id"] == "game-1"
    }
    assert fixture_one_prices == {1.95}
    lifecycle = json.loads((tmp_path / "picks_2026-11-07_lifecycle.json").read_text())
    frozen_row = next(row for row in lifecycle["rows"] if row["game_id"] == "game-1")
    assert frozen_row["book"]["selected_decimal_price"] == 1.95
    assert frozen_row["lifecycle_status"] == "FROZEN"

    games.games[0] = game(
        1,
        home_score=101,
        away_score=90,
        scheduled_utc="2026-11-07T20:00:00Z",
    )
    settled = publish(
        tmp_path,
        games,
        report(changed_rows),
        run_id="official-final-for-fixture-one",
        generated_utc="2026-11-07T20:30:00Z",
    )
    lifecycle = json.loads(Path(settled["pick_lifecycle"]).read_text())
    settled_row = next(row for row in lifecycle["rows"] if row["game_id"] == "game-1")
    draft_row = next(row for row in lifecycle["rows"] if row["game_id"] == "game-2")
    assert settled_row["grade_status"] == "win"
    assert settled_row["lifecycle_status"] == "SETTLED"
    assert draft_row["lifecycle_status"] == "DRAFT"
    assert "lifecycle=SETTLED" in Path(settled["picks_text"]).read_text()


def test_terminal_no_bet_at_cutoff_blocks_later_ticket_candidates(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    games = Store([game(number) for number in (1, 2, 3)])
    no_bet = publish(
        tmp_path,
        games,
        report(rows),
        run_id="no-qualifying-ticket-at-cutoff",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    frozen_no_bet = no_bet["no_bet_decision"]
    assert no_bet["ticket_receipt"] is None
    assert frozen_no_bet["reason"] == "no_qualifying_pre_tip_ticket_at_decision_cutoff"
    state = json.loads(Path(no_bet["ticket_state"]).read_text())
    assert state["frozen_by_date"][DATE]["no_bet"] is True
    assert state["frozen_by_date"][DATE]["no_bet_decision"] == frozen_no_bet

    later = publish(
        tmp_path,
        games,
        report(rows, [acca(rows, acca_id="late-candidate-must-not-publish")]),
        run_id="later-price-cannot-reopen-date",
        generated_utc="2026-11-07T19:20:00Z",
    )

    assert later["ticket_receipt"] is None
    assert later["no_bet_decision"] == frozen_no_bet
    assert not list(tmp_path.glob("auto_tickets_*_no_bet.json"))
    assert "closed by an immutable no-bet decision" in Path(later["ticket_text"]).read_text()


def test_withdrawn_invalid_no_bet_cannot_be_recreated_from_later_candidates(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    games = Store([game(number) for number in (1, 2, 3)])
    first = publish(
        tmp_path,
        games,
        report(rows),
        generated_utc=TICKET_DECISION_AS_OF,
        run_id="invalid-no-bet-source",
    )
    decision = first["no_bet_decision"]
    withdrawal = {
        "decision_id": decision["decision_id"],
        "withdrawn": True,
        "target_date": DATE,
        "reason": "cross_league_source_identity_failure",
        "invalid_decision_type": "no_bet",
    }
    (tmp_path / f"auto_tickets_{DATE}_withdrawn.json").write_text(
        json.dumps(withdrawal, indent=2) + "\n"
    )
    state = json.loads(Path(first["ticket_state"]).read_text())
    state["frozen_by_date"][DATE] = {
        "decision_id": decision["decision_id"],
        "withdrawn": True,
        "final": True,
        "reason": withdrawal["reason"],
    }
    Path(first["ticket_state"]).write_text(json.dumps(state, indent=2) + "\n")

    later = publish(
        tmp_path,
        games,
        report(rows, [acca(rows)]),
        generated_utc="2026-11-07T07:20:00Z",
        run_id="later-candidate-must-not-recreate-invalid-no-bet",
    )

    assert later["ticket_receipt"] is None
    assert later["no_bet_decision"] is None
    assert not (tmp_path / f"auto_tickets_{DATE}_no_bet.json").exists()
    assert (tmp_path / f"auto_tickets_{DATE}_withdrawn.json").exists()


def test_terminal_no_bet_card_refreshes_reconciled_shadow_grades(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    shadow_pick = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    store = Store([game(number) for number in (1, 2, 3, 4)] + history_games)
    no_bet = publish(
        tmp_path,
        store,
        report([*rows, shadow_pick]),
        run_id="no-bet-shadow-at-cutoff",
    )

    frozen_no_bet = no_bet["no_bet_decision"]
    ticket_text_path = Path(no_bet["ticket_text"])
    assert "SHADOW GROUP 1 — 1 audit-only pick (1 ⏳ PENDING)" in ticket_text_path.read_text()

    settled_games = [
        game(1, home_score=100, away_score=90),
        game(2, home_score=100, away_score=90),
        game(3, home_score=100, away_score=90),
        game(4, home_score=100, away_score=80),
        *history_games,
    ]
    later = publish(
        tmp_path,
        Store(settled_games),
        report([]),
        run_id="no-bet-shadow-result-refresh",
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
    )

    refreshed_card = ticket_text_path.read_text()
    assert later["ticket_receipt"] is None
    refreshed_state = json.loads((tmp_path / "auto_tickets_state.json").read_text())
    assert refreshed_state["frozen_by_date"][DATE]["no_bet_decision"] == frozen_no_bet
    assert not list(tmp_path.glob("auto_tickets_*_no_bet.json"))
    assert "closed by an immutable no-bet decision" in refreshed_card
    assert "SHADOW GROUP 1 — 1 audit-only pick (1 ✅ WIN)" in refreshed_card
    assert "[✅ WIN] Home 4 vs Away 4" in refreshed_card


def test_historical_unfrozen_scan_card_regrades_shadows_without_creating_a_decision(tmp_path):
    shadow_pick = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    first = publish(
        tmp_path,
        Store([game(4)] + history_games),
        report([shadow_pick]),
        generated_utc=AS_OF,
        run_id="historical-unfrozen-shadow",
    )
    card_path = Path(first["ticket_text"])
    ledger_path = Path(first["dated_picks"])
    original = json.loads(ledger_path.read_text())[0]
    assert first["ticket_receipt"] is None
    assert not (tmp_path / f"auto_tickets_{DATE}_no_bet.json").exists()
    assert "[⏳ PENDING] Home 4 vs Away 4" in card_path.read_text()

    later = publish(
        tmp_path,
        Store([game(4, home_score=100, away_score=80)] + history_games),
        report([]),
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
        run_id="historical-unfrozen-shadow-result-refresh",
    )

    refreshed = card_path.read_text()
    reconciled = json.loads(ledger_path.read_text())[0]
    assert later["historical_ticket_audit_cards_refreshed"] == [DATE]
    assert "HISTORICAL SCAN ARCHIVE" in refreshed
    assert "does not create, replace, or retrospectively freeze" in refreshed
    assert "[✅ WIN] Home 4 vs Away 4" in refreshed
    assert "⏳ PENDING" not in refreshed
    assert not (tmp_path / f"auto_tickets_{DATE}_decision.json").exists()
    assert not (tmp_path / f"auto_tickets_{DATE}_no_bet.json").exists()
    for key in ("pick_id", "forecast_id", "bucket", "scheduled_utc"):
        assert reconciled[key] == original[key]
    assert reconciled["grade_status"] == "win"


def test_historical_pending_cards_stay_byte_preserved_when_raw_ledger_is_unavailable(tmp_path):
    shadow_pick = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    first = publish(
        tmp_path,
        Store([game(4)] + history_games),
        report([shadow_pick]),
        generated_utc=AS_OF,
        run_id="historical-shadow-before-ledger-eviction",
    )
    pick_card = Path(first["picks_text"])
    ticket_card = Path(first["ticket_text"])
    pick_bytes = pick_card.read_bytes()
    ticket_bytes = ticket_card.read_bytes()
    Path(first["dated_picks"]).unlink()

    later = publish(
        tmp_path,
        Store([game(4, home_score=100, away_score=80)] + history_games),
        report([]),
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
        run_id="historical-shadow-without-retained-ledger",
    )

    assert later["historical_ticket_audit_cards_refreshed"] == []
    assert pick_card.read_bytes() == pick_bytes
    assert ticket_card.read_bytes() == ticket_bytes
    assert not (tmp_path / f"auto_tickets_{DATE}_decision.json").exists()
    assert not (tmp_path / f"auto_tickets_{DATE}_no_bet.json").exists()


def test_historical_ticket_audit_reconciliation_keeps_future_shadow_draft(tmp_path):
    shadow_pick = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    shadow_pick["scheduled_utc"] = "2026-11-20T20:00:00Z"
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    first = publish(
        tmp_path,
        Store([game(4, scheduled_utc="2026-11-20T20:00:00Z")] + history_games),
        report([shadow_pick]),
        generated_utc=AS_OF,
        run_id="historical-future-shadow",
    )
    card_path = Path(first["ticket_text"])

    later = publish(
        tmp_path,
        Store([game(4, scheduled_utc="2026-11-20T20:00:00Z")] + history_games),
        report([]),
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
        run_id="historical-future-shadow-refresh",
    )

    lifecycle = json.loads((tmp_path / f"picks_{DATE}_lifecycle.json").read_text())
    row = next(row for row in lifecycle["rows"] if row["game_id"] == "game-4")
    assert later["historical_ticket_audit_cards_refreshed"] == [DATE]
    assert row["grade_status"] == "pending"
    assert row["lifecycle_status"] == "DRAFT"
    assert "[⏳ PENDING] Home 4 vs Away 4" in card_path.read_text()
    assert not (tmp_path / f"auto_tickets_{DATE}_decision.json").exists()
    assert not (tmp_path / f"auto_tickets_{DATE}_no_bet.json").exists()


def test_persisted_performance_is_compact_and_points_to_immutable_receipt(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    rows[0]["team_history"] = {"large_debug_payload": "x" * 100_000}
    result = publish(
        tmp_path,
        Store([game(number) for number in (1, 2, 3)]),
        report(rows, [acca(rows)]),
    )

    stored = Path(result["performance"]).read_bytes()
    performance = json.loads(stored)
    day = performance["history"][0]
    leg = day["positions"][0]["legs"][0]
    assert "compact_settlement_summary" in performance["history_detail"]
    assert day["receipt_path"] == f"auto_tickets_{DATE}_decision.json"
    assert "accas" not in day and "singles" not in day
    assert "team_history" not in leg
    assert "prediction" not in leg
    assert len(stored) < 10_000


def test_later_scan_refreshes_historical_card_grades_without_rewriting_receipt(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    shadow_pick = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    store = Store([game(number) for number in (1, 2, 3, 4)] + history_games)
    first = publish(
        tmp_path,
        store,
        report([*rows, shadow_pick], [acca(rows)]),
    )
    receipt_path = Path(first["ticket_receipt"])
    receipt_bytes = receipt_path.read_bytes()
    ticket_text_path = Path(first["ticket_text"])
    initial_card = ticket_text_path.read_text()
    assert "[PAPER 3-LEG ACCA #1]" in initial_card
    assert "UNPRICED AUDIT-ONLY SHADOW GROUPS" in initial_card
    assert "SHADOW GROUP 1 — 1 audit-only pick (1 ⏳ PENDING)" in initial_card

    settled_games = [
        game(1, home_score=90, away_score=100),
        game(2, home_score=110, away_score=90),
        game(3, home_score=100, away_score=90),
        game(4, home_score=100, away_score=80),
        *history_games,
    ]
    later = publish(
        tmp_path,
        Store(settled_games),
        report([]),
        run_id="next-day-result-refresh",
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
    )

    refreshed_card = ticket_text_path.read_text()
    assert "[PAPER 3-LEG ACCA #1] @5.832" in refreshed_card
    assert "· ❌ LOSS" in refreshed_card
    assert "Home 1 vs Away 1" in refreshed_card
    assert "· ELIGIBLE_CLEAN · ❌ LOSS" in refreshed_card
    assert "SHADOW GROUP 1 — 1 audit-only pick (1 ✅ WIN)" in refreshed_card
    assert "[✅ WIN] Home 4 vs Away 4" in refreshed_card
    assert receipt_path.read_bytes() == receipt_bytes

    performance = json.loads(Path(later["performance"]).read_text())
    assert performance["pending_positions"] == 0
    assert performance["unresolved_result_legs"] == 0
    assert performance["history"][0]["positions"][0]["grade_status"] == "loss"


def test_ncaam_historical_card_refreshes_priced_ineligible_shadow_grades(tmp_path):
    single = forecast(1)
    single["league"] = League.NCAA_M.value
    single["calibrated_probability"] = 0.82
    band = {
        "league": League.NCAA_M.value,
        "market": "moneyline",
        "period": "full_game",
        "model": "provider-history",
        "probability_band": "0.80-<0.90",
        "individual_odds_band": "1.50-<2.00",
        "candidate_pick_count": 1,
        "historical_pick_count": 14,
        "wins": 12,
        "losses": 2,
        "pushes": 0,
        "observed_roi": 0.16,
        "recency_weighted_roi": 0.16,
        "parent_roi": 0.08,
        "adjusted_roi": 0.11,
        "qualifies": True,
    }
    paper_filter = {
        "candidate_pick_count": 1,
        "candidate_band_count": 1,
        "qualifying_pick_count": 1,
        "qualifying_band_count": 1,
        "historical_unique_pick_count": 14,
        "candidate_band_details": {single["forecast_id"]: band},
        "bands": [band],
        "status": "applied",
    }
    shadow = forecast(
        2,
        price=1.8,
        eligible=False,
        reasons=["insufficient_team_specific_history"],
        calibration_n=10,
    )
    shadow["league"] = League.NCAA_M.value
    shadow["calibrated_probability"] = 0.85
    market_report = report([single, shadow])
    market_report["accas"].update(
        paper_results=[],
        paper_single_picks=[{**single, "individual_pick_roi_band": band}],
        paper_pick_filter=paper_filter,
    )

    first = publish_operator_reports(
        Store([game(1, league=League.NCAA_M), game(2, league=League.NCAA_M)]),
        League.NCAA_M,
        market_report,
        tmp_path,
        target_date=DATE,
        generated_utc=TICKET_DECISION_AS_OF,
        run_id="ncaa-single-and-shadow",
    )
    receipt_path = Path(first["ticket_receipt"])
    receipt_bytes = receipt_path.read_bytes()
    card_path = Path(first["ticket_text"])
    initial_card = card_path.read_text()
    assert "[PAPER SINGLE #1]" in initial_card
    assert "SHADOW GROUP 1 — 1 priced-ineligible audit-only pick (1 ⏳ PENDING)" in initial_card

    later = publish_operator_reports(
        Store(
            [
                game(1, league=League.NCAA_M, home_score=100, away_score=90),
                game(2, league=League.NCAA_M, home_score=100, away_score=90),
            ]
        ),
        League.NCAA_M,
        report([]),
        tmp_path,
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
        run_id="ncaa-results-refresh",
    )

    refreshed = card_path.read_text()
    assert "[PAPER SINGLE #1] @1.800" in refreshed
    assert "· ✅ WIN" in refreshed
    assert "SHADOW GROUP 1 — 1 priced-ineligible audit-only pick (1 ✅ WIN)" in refreshed
    assert "[✅ WIN] Home 2 vs Away 2" in refreshed
    assert receipt_path.read_bytes() == receipt_bytes
    assert json.loads(Path(later["performance"]).read_text())["pending_positions"] == 0


def test_withdrawn_ticket_survives_old_cache_without_becoming_a_live_position(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    store = Store([game(number) for number in (1, 2, 3)])
    first = publish(tmp_path, store, report(rows, [acca(rows)]))
    receipt_path = Path(first["ticket_receipt"])
    frozen_bytes = receipt_path.read_bytes()
    state_path = Path(first["ticket_state"])
    state = json.loads(state_path.read_text())
    state["frozen_by_date"][DATE].update(
        withdrawn=True,
        decision_id="run-1",
        withdrawal_reason="model_integrity",
    )
    state_path.write_text(json.dumps(state, indent=2) + "\n")

    # Even if an old cache restores the receipt and new candidates arrive, this
    # date stays closed and the withdrawn card contributes no stake or results.
    second = publish(
        tmp_path,
        store,
        report(rows, [acca(rows, acca_id="replacement")]),
        run_id="later-scan",
    )
    assert second["ticket_receipt"] is None
    assert receipt_path.read_bytes() == frozen_bytes
    performance = json.loads(Path(second["performance"]).read_text())
    assert performance["history"] == []
    assert performance["pending_accas"] == 0
    assert performance["paper_bank_units"] == 100.0
    text = Path(second["ticket_text"]).read_text()
    assert "withdrawn for model-integrity failure" in text
    assert "closed to replacement ticket publication" in text
    assert json.loads(state_path.read_text())["frozen_by_date"][DATE]["withdrawn"] is True


def test_historical_withdrawn_card_regrades_shadows_without_reviving_receipt(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    shadow_pick = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    first = publish(
        tmp_path,
        Store([*(game(number) for number in (1, 2, 3, 4)), *history_games]),
        report([*rows, shadow_pick], [acca(rows)]),
        run_id="withdrawn-shadow-receipt",
    )
    receipt_path = Path(first["ticket_receipt"])
    receipt_bytes = receipt_path.read_bytes()
    card_path = Path(first["ticket_text"])
    state_path = Path(first["ticket_state"])
    state = json.loads(state_path.read_text())
    state["frozen_by_date"][DATE].update(withdrawn=True, decision_id="withdrawn-shadow-receipt")
    state_path.write_text(json.dumps(state, indent=2) + "\n")
    # Materialise the Git-durable withdrawal marker while the original slate
    # is still the target date.
    publish(
        tmp_path,
        Store([*(game(number) for number in (1, 2, 3, 4)), *history_games]),
        report([]),
        run_id="materialise-withdrawal",
    )
    withdrawal_path = tmp_path / f"auto_tickets_{DATE}_withdrawn.json"
    assert withdrawal_path.exists()

    later = publish(
        tmp_path,
        Store(
            [
                *(game(number, home_score=100, away_score=90) for number in (1, 2, 3)),
                game(4, home_score=100, away_score=80),
                *history_games,
            ]
        ),
        report([]),
        target_date="2026-11-12",
        generated_utc="2026-11-12T18:00:00Z",
        run_id="withdrawn-shadow-result-refresh",
    )

    refreshed = card_path.read_text()
    assert later["historical_ticket_audit_cards_refreshed"] == [DATE]
    assert "withdrawn for model-integrity failure" in refreshed
    assert "HISTORICAL SCAN ARCHIVE" not in refreshed
    assert "[✅ WIN] Home 4 vs Away 4" in refreshed
    assert receipt_path.read_bytes() == receipt_bytes
    assert withdrawal_path.exists()
    assert json.loads(Path(later["performance"]).read_text())["history"] == []


def test_withdrawn_sidecar_written_and_blocks_adoption_without_state_lock(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    store = Store([game(number) for number in (1, 2, 3)])
    first = publish(tmp_path, store, report(rows, [acca(rows)]))
    state_path = Path(first["ticket_state"])
    # Simulate manual withdrawal via state.json (as in previous test) — next run must materialize sidecar.
    state = json.loads(state_path.read_text())
    state["frozen_by_date"][DATE].update(withdrawn=True, decision_id="run-1")
    state_path.write_text(json.dumps(state, indent=2) + "\n")
    publish(tmp_path, store, report(rows, [acca(rows, acca_id="replacement")]), run_id="later-scan")
    sidecar = tmp_path / f"auto_tickets_{DATE}_withdrawn.json"
    assert sidecar.exists()
    assert json.loads(sidecar.read_text())["decision_id"] == "run-1"
    # State rollback + receipt still present — sidecar alone must keep date suppressed.
    state = json.loads(state_path.read_text())
    del state["frozen_by_date"][DATE]["withdrawn"]
    state_path.write_text(json.dumps(state, indent=2) + "\n")
    assert sidecar.exists()
    blocked = publish(
        tmp_path, store, report(rows, [acca(rows, acca_id="another")]), run_id="third-scan"
    )
    assert blocked["ticket_receipt"] is None
    assert "withdrawn for model-integrity failure" in Path(blocked["ticket_text"]).read_text()


def test_withdrawn_sidecar_drives_performance_exclusion_and_publish_skip(tmp_path):
    # Direct sidecar without state withdrawn flag — performance must still exclude.
    rows = [forecast(number) for number in (1, 2, 3)]
    store = Store([game(number) for number in (1, 2, 3)])
    first = publish(tmp_path, store, report(rows, [acca(rows)]))
    state_path = Path(first["ticket_state"])
    sidecar = tmp_path / f"auto_tickets_{DATE}_withdrawn.json"
    sidecar.write_text(
        json.dumps({"decision_id": "run-1", "withdrawn": True, "target_date": DATE}) + "\n"
    )
    # Remove withdrawn flag from state to prove sidecar drives exclusion.
    state = json.loads(state_path.read_text())
    if DATE in state["frozen_by_date"]:
        state["frozen_by_date"][DATE].pop("withdrawn", None)
    state_path.write_text(json.dumps(state, indent=2) + "\n")
    second = publish(
        tmp_path,
        store,
        report(rows, [acca(rows, acca_id="blocked-candidate")]),
        run_id="sidecar-only",
    )
    assert second["ticket_receipt"] is None
    assert "withdrawn for model-integrity failure" in Path(second["ticket_text"]).read_text()
    performance = json.loads(Path(second["performance"]).read_text())
    assert performance["history"] == []


def test_push_leg_is_removed_from_effective_acca_price(tmp_path):
    rows = [
        forecast(1, price=2.0),
        forecast(
            2,
            market="total",
            selection="under",
            price=1.5,
            reasons=["push_risk_requires_leg_void_rules"],
            eligible=False,
        ),
    ]
    ticket = acca(rows)
    ticket["combined_decimal_odds"] = 3.0
    games = [
        game(1, home_score=110, away_score=100),
        game(2, total=200),
    ]
    first = publish(tmp_path, Store(games), report(rows, [ticket]))
    performance = json.loads(Path(first["performance"]).read_text())
    settled = performance["history"][0]["positions"][0]
    assert settled["leg_outcomes"] == ["win", "push"]
    assert settled["grade_status"] == "win"
    assert settled["effective_decimal_odds"] == 2.0
    assert settled["profit_units"] == pytest.approx(1.0)
    picks = json.loads(Path(first["dated_picks"]).read_text())
    assert [row["grade_status"] for row in picks] == ["win", "push"]


def test_acca_is_a_loss_as_soon_as_any_leg_loses_while_other_legs_are_pending(tmp_path):
    rows = [forecast(1), forecast(2)]
    result = publish(
        tmp_path,
        Store([game(1, home_score=90, away_score=100), game(2)]),
        report(rows, [acca(rows)]),
    )

    performance = json.loads(Path(result["performance"]).read_text())
    position = performance["history"][0]["positions"][0]
    assert position["leg_outcomes"] == ["loss", None]
    assert position["grade_status"] == "loss"
    assert position["unresolved_legs"] == 1
    assert position["profit_units"] == -position["stake_units"]
    assert performance["settled_accas"] == 1
    assert performance["pending_accas"] == 0
    assert "· ❌ LOSS" in Path(result["ticket_text"]).read_text()
    performance_text = Path(result["performance_text"]).read_text()
    record_line = next(line for line in performance_text.splitlines() if line.startswith("RECORD"))
    bet_day_line = next(
        line for line in performance_text.splitlines() if line.startswith("  2026-11-07")
    )
    assert "❌ LOSS 1L" in record_line
    assert "✅ WIN" not in record_line
    assert "➖ PUSH" not in record_line
    assert "❌ LOSS 1L" in bet_day_line
    assert "✅ WIN" not in bet_day_line
    assert "➖ PUSH" not in bet_day_line


@pytest.mark.parametrize(
    ("result_case", "expected_resolution"),
    [
        ("missing_game", "result_unresolvable"),
        ("unreconciled_final", "result_unresolvable"),
        (GameStatus.SCHEDULED, "awaiting_game"),
        (GameStatus.LIVE, "awaiting_game"),
        (GameStatus.POSTPONED, "awaiting_game"),
        (GameStatus.CANCELLED, "result_unresolvable"),
        (GameStatus.ABANDONED, "result_unresolvable"),
        (GameStatus.UNKNOWN, "result_unresolvable"),
    ],
)
def test_unresolvable_leg_results_are_distinguished_from_waiting_games(
    tmp_path, result_case, expected_resolution
):
    row = forecast(1)
    if result_case == "missing_game":
        store = Store([])
    elif result_case == "unreconciled_final":
        unreconciled = game(1, home_score=90, away_score=100)
        unreconciled.actual.home_quarters[0] += 1.0
        store = Store([unreconciled])
    else:
        store = Store([game(1, status=result_case)])

    result = publish(tmp_path, store, report([row], [acca([row])]))

    performance = json.loads(Path(result["performance"]).read_text())
    position = performance["history"][0]["positions"][0]
    leg = position["legs"][0]
    expected_awaiting = int(expected_resolution == "awaiting_game")
    expected_unresolvable = int(expected_resolution == "result_unresolvable")
    assert position["grade_status"] == "pending"
    assert position["unresolved_legs"] == 1
    assert position["awaiting_game_legs"] == expected_awaiting
    assert position["result_unresolvable_legs"] == expected_unresolvable
    assert leg["result_resolution_status"] == expected_resolution
    assert performance["awaiting_game_legs"] == expected_awaiting
    assert performance["result_unresolvable_legs"] == expected_unresolvable
    assert performance["unresolved_result_legs"] == 1
    assert performance["awaiting_game_legs_open"] == expected_awaiting
    assert (
        f"{expected_awaiting} awaiting legs in open tickets · "
        f"{expected_unresolvable} result unresolvable"
    ) in Path(result["performance_text"]).read_text()


def test_all_push_acca_returns_stake_without_a_win_loss_decision(tmp_path):
    rows = [
        forecast(1, market="total", selection="under", price=1.5, eligible=False),
        forecast(2, market="total", selection="under", price=1.5, eligible=False),
    ]
    ticket = acca(rows)
    ticket["combined_decimal_odds"] = 2.25
    result = publish(
        tmp_path,
        Store([game(1, total=200), game(2, total=200)]),
        report(rows, [ticket]),
    )
    performance = json.loads(Path(result["performance"]).read_text())
    assert performance["settled_accas"] == 1
    assert performance["pushes"] == 1
    assert performance["hit_rate"] is None
    assert performance["profit_units"] == 0.0
    assert performance["roi"] == 0.0
    assert performance["paper_bank_units"] == 100.0
    assert "no win/loss decisions yet" in Path(result["performance_text"]).read_text()


def test_empty_ticket_card_summarizes_no_acca_without_printing_candidate_funnel():
    band = {
        "market": "moneyline",
        "period": "full_game",
        "probability_band": "0.60-<0.70",
        "individual_odds_band": "1.50-<2.00",
        "historical_pick_count": 12,
        "recency_weighted_roi": 0.12,
        "adjusted_roi": 0.08,
        "qualifies": True,
    }
    candidate_funnel = {
        "scan_rows": 50,
        "provisional_sample_only_rows": 7,
        "paper_candidate_rows": 7,
        "paper_single_picks": 2,
        "paper_single_games": 1,
        "paper_accas": 0,
        "strict_accas": 0,
        "eligibility_blockers": {"insufficient_walk_forward_samples": 7},
        "paper_pick_filter": {
            "candidate_pick_count": 7,
            "qualifying_pick_count": 2,
            "qualifying_band_count": 1,
            "historical_unique_pick_count": 12,
            "bands": [band],
            "status": "applied",
        },
    }
    text = _render_empty_ticket_scan(
        league=League.NBA,
        target_date=DATE,
        generated_utc=AS_OF,
        performance={
            "paper_bank_units": 100.0,
            "paper_free_units": 100.0,
            "paper_committed_units": 0.0,
        },
        timezone_name="UTC",
        candidate_funnel=candidate_funnel,
    )

    assert (
        "NO MULTI-LEG PAPER ACCA — 2 of 7 candidate picks passed individual-pick ROI; "
        "only 1 distinct game qualifies; 2 are required."
    ) in text
    assert text.index("NO MULTI-LEG PAPER ACCA") < text.index("CURRENT PAPER BANK")
    assert "CANDIDATE FUNNEL" not in text
    assert "50 scan rows" not in text
    assert "recency ROI" not in text
    assert "insufficient_walk_forward_samples" not in text


def test_empty_ticket_card_names_the_gate_that_stopped_the_acca():
    """Nine picks can qualify for a single and still be no ticket at all.

    Measured on the 2026-11-24 NCAA_W card: "9 of 14 candidate picks passed
    individual-pick ROI; no multi-leg acca was produced". The second clause
    blamed the acca step, which had nothing to choose from — every qualifying
    pick failed `acca_eligible`. The card now names the gate and its blockers.
    """

    candidate_funnel = {
        "scan_rows": 60,
        "paper_candidate_rows": 14,
        "paper_single_picks": 9,
        "paper_single_games": 7,
        "paper_pick_filter": {"candidate_pick_count": 14, "qualifying_pick_count": 9},
        "paper_accas": 0,
        "strict_accas": 0,
        "paper_acca_eligible_games": 0,
        "paper_acca_eligible_rows": 0,
        "paper_acca_blockers": ["no_exact_bookmaker_market"],
    }
    text = _render_empty_ticket_scan(
        league=League.NCAA_W,
        target_date=DATE,
        generated_utc=AS_OF,
        performance={
            "paper_bank_units": 100.0,
            "paper_free_units": 100.0,
            "paper_committed_units": 0.0,
        },
        timezone_name="UTC",
        candidate_funnel=candidate_funnel,
    )

    assert (
        "NO MULTI-LEG PAPER ACCA — 9 of 14 candidate picks passed individual-pick ROI; "
        "no ROI-qualified pick is ticket-eligible" in text
    )
    assert "blockers: no_exact_bookmaker_market" in text
    assert "no multi-leg acca was produced" not in text

    # One eligible game reads as one, not as an unexplained absence.
    candidate_funnel["paper_acca_eligible_games"] = 1
    single_game = _render_empty_ticket_scan(
        league=League.NCAA_W,
        target_date=DATE,
        generated_utc=AS_OF,
        performance={
            "paper_bank_units": 100.0,
            "paper_free_units": 100.0,
            "paper_committed_units": 0.0,
        },
        timezone_name="UTC",
        candidate_funnel=candidate_funnel,
    )
    assert "only 1 distinct game is ticket-eligible" in single_game

    # Two or more eligible games with no ticket keeps the honest generic line:
    # something else stopped it, and the funnel has not named that case.
    candidate_funnel["paper_acca_eligible_games"] = 2
    both_games = _render_empty_ticket_scan(
        league=League.NCAA_W,
        target_date=DATE,
        generated_utc=AS_OF,
        performance={
            "paper_bank_units": 100.0,
            "paper_free_units": 100.0,
            "paper_committed_units": 0.0,
        },
        timezone_name="UTC",
        candidate_funnel=candidate_funnel,
    )
    assert "no multi-leg acca was produced" in both_games


def _no_bet_card(no_bet_decision, *, league=League.NCAA_M):
    return _render_empty_ticket_scan(
        league=league,
        target_date=DATE,
        generated_utc=AS_OF,
        performance={
            "paper_bank_units": 100.0,
            "paper_free_units": 100.0,
            "paper_committed_units": 0.0,
        },
        timezone_name="UTC",
        # A no-bet card is re-rendered on every later run with an empty current
        # funnel; only the frozen decision holds the decision-time evidence.
        candidate_funnel={},
        no_bet_decision=no_bet_decision,
    )


def test_no_bet_card_states_the_frozen_decision_funnel_not_the_regrade_scan():
    """The no-bet status line must describe the decision, not the regrade scan.

    Measured on NCAA_M 2026-12-05: the frozen no-bet recorded 125 candidate
    picks at the 10:00Z cutoff (16 passed the hard gates, none qualified --
    filter status no_positive_historical_roi_band), yet the re-rendered card
    printed the empty-funnel text "no current forecasts were generated", which
    contradicted the decision it reported and read as a timing bug.
    """

    text = _no_bet_card(
        {
            "schema_version": "magolide.no_bet_decision",
            "status": "frozen_no_bet",
            "frozen_at": AS_OF,
            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
            "paper_pick_filter": {
                "candidate_pool_pick_count": 125,
                "candidate_with_point_in_time_price_count": 125,
                "candidate_pick_count": 16,
                "qualifying_pick_count": 0,
                "status": "no_positive_historical_roi_band",
            },
        }
    )
    assert (
        "NO PAPER BET — 16 of 125 candidate picks (125 with point-in-time prices) "
        "passed the paper filter's gates at the decision cutoff; none "
        "qualified for a ticket (filter status: no_positive_historical_roi_band)."
    ) in text
    assert "no current forecasts were generated" not in text


def test_no_bet_card_states_empty_pool_when_the_decision_saw_no_candidates():
    """A decision that genuinely held no candidates says so, with the filter status.

    Measured on NCAA_M 2026-12-27: the noon scan's market report existed but
    its candidate pool was 0 (US books posted no overnight lines the day after
    Christmas), filter status no_eligible_candidate_picks.
    """

    text = _no_bet_card(
        {
            "schema_version": "magolide.no_bet_decision",
            "status": "frozen_no_bet",
            "frozen_at": AS_OF,
            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
            "paper_pick_filter": {
                "candidate_pool_pick_count": 0,
                "candidate_with_point_in_time_price_count": 0,
                "candidate_pick_count": 0,
                "qualifying_pick_count": 0,
                "status": "no_eligible_candidate_picks",
            },
        }
    )
    assert (
        "NO PAPER BET — the decision-time scan held no candidate picks for the "
        "paper filter (candidate pool 0) (filter status: no_eligible_candidate_picks)."
    ) in text
    assert "no current forecasts were generated" not in text


def test_no_bet_card_keeps_legacy_text_without_frozen_filter_counts():
    """Decisions older than the compact filter keep the previous generic text."""

    text = _no_bet_card(
        {
            "schema_version": "magolide.no_bet_decision",
            "status": "frozen_no_bet",
            "frozen_at": AS_OF,
            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
            "paper_pick_filter": {"status": "applied"},
        }
    )
    assert "NO PAPER BET — no current forecasts were generated." in text

    text = _no_bet_card(
        {
            "schema_version": "magolide.no_bet_decision",
            "status": "frozen_no_bet",
            "frozen_at": AS_OF,
            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
        }
    )
    assert "NO PAPER BET — no current forecasts were generated." in text


def test_no_bet_card_counts_candidates_that_passed_no_gates():
    """Pool > 0 with zero hard-gate survivors names the gate status, not 'no forecasts'."""

    text = _no_bet_card(
        {
            "schema_version": "magolide.no_bet_decision",
            "status": "frozen_no_bet",
            "frozen_at": AS_OF,
            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
            "paper_pick_filter": {
                "candidate_pool_pick_count": 58,
                "candidate_with_point_in_time_price_count": 58,
                "candidate_pick_count": 0,
                "qualifying_pick_count": 0,
                "status": "no_book_beating_segment_candidates",
            },
        }
    )
    assert (
        "NO PAPER BET — 58 candidate picks (58 with point-in-time prices) entered "
        "the paper filter at the decision cutoff; none passed its gates "
        "(filter status: no_book_beating_segment_candidates)."
    ) in text
    assert "no current forecasts were generated" not in text


def test_pick_buckets_render_latest_logical_rows_and_audit_excludes_same_day(tmp_path):
    rows = [
        forecast(1),
        forecast(2, eligible=False, reasons=["insufficient_walk_forward_samples"], calibration_n=4),
        forecast(
            3,
            price=None,
            eligible=False,
            reasons=["no_exact_bookmaker_market", "insufficient_walk_forward_samples"],
            calibration_n=0,
        ),
        forecast(4, eligible=False),
    ]
    result = publish(tmp_path, Store([game(number) for number in range(1, 5)]), report(rows))
    text = Path(result["picks_text"]).read_text()
    assert "ELIGIBLE CLEAN PICKS" in text
    assert "CAUTION PICKS" in text
    assert "WATCHLIST — NO MATCHED ODDS" in text
    assert "SKIPPED — INELIGIBLE" in text
    assert "Active summary: ELIGIBLE_CLEAN=1" in text
    assert "Logical picks shown: 4 · superseded observations: 0" in text
    assert "Total archived pick evidence rows: 4" in text
    assert result["ticket_receipt"] is None
    ticket_text = Path(result["ticket_text"]).read_text()
    assert (
        "NO PAPER BET — no ROI-qualified paper singles or multi-leg acca in this scan."
        in ticket_text
    )
    assert ticket_text.index("NO PAPER BET") < ticket_text.index("CURRENT PAPER BANK")
    assert (
        "UNPRICED AUDIT-ONLY SHADOW GROUPS — 0 QUALIFY "
        "(1 audited; requires ≥70% historical success, n>10)"
    ) in ticket_text
    assert "forecast=forecast-3-moneyline-home" not in ticket_text
    assert "All candidates remain individually recorded in the audit ledger" in ticket_text
    assert "CANDIDATE FUNNEL" not in ticket_text
    assert "Individual-pick ROI filter" not in ticket_text
    assert result["candidate_funnel"] == {
        "scan_rows": 4,
        "exact_priced_rows": 3,
        "calibration_sufficient_rows": 2,
        "priced_and_calibrated_rows": 2,
        "eligible_rows": 1,
        "eligible_rows_without_calibration_sufficiency": 0,
        "funnel_reconciliation": {
            "eligible_rows_exceed_calibrated_rows": False,
            "explained_by_rows_admitted_without_calibration_sufficiency": 0,
            "unexplained_eligible_rows": 0,
        },
        "eligible_games": 1,
        "provisional_sample_only_rows": 1,
        "provisional_sample_only_games": 1,
        "paper_candidate_rows": 2,
        "paper_candidate_games": 2,
        "paper_single_picks": 0,
        "paper_single_games": 0,
        "paper_accas": 0,
        "strict_accas": 0,
        "required_games": 3,
        "effective_paper_legs": None,
        "eligibility_blockers": {
            "below_calibrated_probability_floor": 1,
            "insufficient_walk_forward_samples": 2,
            "no_exact_bookmaker_market": 1,
        },
    }
    ticket_state = json.loads(Path(result["ticket_state"]).read_text())
    assert ticket_state["scans"][-1]["candidate_funnel"] == result["candidate_funnel"]
    unpriced_scan = ticket_state["scans"][-1]["unpriced_audit"]
    assert unpriced_scan["audit_only"] is True
    assert unpriced_scan["ticketable"] is False
    assert unpriced_scan["stake_units"] == 0.0
    assert unpriced_scan["count"] == 1
    assert unpriced_scan["grade_counts"] == {"pending": 1}
    assert unpriced_scan["price_evidence_counts"] == {"UNMATCHED": 1}
    assert "candidate_records" not in unpriced_scan
    records = result["unpriced_audit"]["candidate_records"]
    assert len(records) == 1
    assert records[0]["candidate_id"] == "forecast-3-moneyline-home"
    assert records[0]["market"] == "moneyline"
    assert records[0]["selection"] == "home"
    assert records[0]["price"] is None
    assert records[0]["ticket_id"] is None
    assert records[0]["ticket_status"] == "audit_only_no_exact_selected_price"
    assert records[0]["ticketable"] is False
    assert records[0]["stake_units"] == 0.0
    assert records[0]["historical_success_rate"] is None
    assert records[0]["historical_success_decisions"] == 0
    assert records[0]["historical_success_qualifies"] is False
    assert records[0]["historical_success_status"] == "insufficient_history"
    assert unpriced_scan["historical_success_qualified_count"] == 0
    assert unpriced_scan["historical_success_policy"]["threshold_at_least"] == 0.70
    assert unpriced_scan["historical_success_policy"]["minimum_decisions_exclusive"] == 10
    assert result["counts"]["current_unpriced_picks"] == 1
    assert result["counts"]["dated_unpriced_audit_picks"] == 1
    buckets = {row["bucket"] for row in json.loads(Path(result["dated_picks"]).read_text())}
    assert buckets == {"ELIGIBLE_CLEAN", "CAUTION", "WATCHLIST_NO_ODDS", "SKIPPED_INELIGIBLE"}
    audit = json.loads(Path(result["rolling_audit"]).read_text())
    assert audit["archived_pick_rows"] == 4
    assert audit["same_day_rows_excluded"] == 4
    assert audit["settled_picks"] == 0


def test_roi_qualified_pick_is_published_as_a_paper_single_without_an_acca(tmp_path):
    row = forecast(1)
    band = {
        "league": "NBA",
        "market": "moneyline",
        "period": "full_game",
        "model": "provider-history",
        "probability_band": "0.60-<0.70",
        "individual_odds_band": "1.50-<2.00",
        "candidate_pick_count": 1,
        "historical_pick_count": 6,
        "wins": 6,
        "losses": 0,
        "pushes": 0,
        "observed_roi": 0.8,
        "recency_weighted_roi": 0.8,
        "parent_roi": 0.0,
        "adjusted_roi": 0.2,
        "qualifies": True,
    }
    paper_filter = {
        "candidate_pick_count": 1,
        "candidate_band_count": 1,
        "qualifying_pick_count": 1,
        "qualifying_band_count": 1,
        "historical_unique_pick_count": 6,
        "candidate_band_details": {row["forecast_id"]: band},
        "bands": [band],
        "status": "applied",
    }
    market_report = report([row])
    market_report["accas"].update(
        paper_results=[],
        strict_results=[],
        requested_legs=3,
        effective_paper_legs=None,
        paper_single_picks=[{**row, "individual_pick_roi_band": band}],
        paper_pick_filter=paper_filter,
    )

    result = publish(tmp_path, Store([game(1)]), market_report)

    today = json.loads(Path(result["picks_today"]).read_text())
    assert len(today) == 1
    assert today[0]["paper_roi_band_eligible"] is True
    assert today[0]["paper_roi_band"]["qualifies"] is True
    picks_text = Path(result["picks_text"]).read_text()
    assert "PAPER SINGLE · NBA moneyline full_game" in picks_text
    assert "ROI-qualified individual paper singles: 1" in picks_text
    assert result["ticket_receipt"] is not None
    receipt = json.loads(Path(result["ticket_receipt"]).read_text())
    assert receipt["status"] == "frozen"
    assert receipt["paper_only"] is True
    assert receipt["accas"] == []
    assert len(receipt["singles"]) == 1
    single = receipt["singles"][0]
    assert single["ticket_type"] == "single"
    assert single["leg_count"] == 1
    assert single["stake_units"] == 1.0
    assert single["combined_decimal_odds"] == 1.8
    assert single["estimated_win_probability"] == 0.62
    assert single["estimated_joint_win_probability"] == 0.62
    assert single["individual_pick_filter"] == paper_filter
    assert single["legs"][0]["individual_pick_roi_band"] == band
    ticket_text = Path(result["ticket_text"]).read_text()
    assert "[PAPER SINGLE #1]" in ticket_text
    assert "1 paper single · 1 ticket publication" in ticket_text
    assert "ROI band: NBA moneyline full_game" in ticket_text
    assert "NO MULTI-LEG PAPER ACCA" not in ticket_text
    assert "CANDIDATE FUNNEL" not in ticket_text
    assert "recency ROI" not in ticket_text
    assert result["candidate_funnel"]["paper_single_picks"] == 1
    assert result["candidate_funnel"]["paper_pick_filter"] == paper_filter
    ticket_state = json.loads(Path(result["ticket_state"]).read_text())
    saved_funnel = ticket_state["scans"][-1]["candidate_funnel"]
    assert saved_funnel.keys() == result["candidate_funnel"].keys()
    assert saved_funnel["paper_single_picks"] == 1
    expected_filter = {
        key: value
        for key, value in paper_filter.items()
        if key not in {"candidate_band_details", "bands"}
    }
    assert saved_funnel["paper_pick_filter"] == expected_filter
    assert ticket_state["scans"][-1]["fresh_single_tickets"] == 1
    assert result["counts"]["published_accas"] == 0
    assert result["counts"]["published_singles"] == 1
    # These counters describe the stored receipt, not this run's funnel: on
    # 2026-11-24 NCAA_M's receipt was frozen holding five accas built before the
    # leg-price floor existed, and reading it beside a zero-acca funnel looked
    # like a contradiction. The label makes the scope explicit.
    assert result["counts"]["published_counts_scope"] == "stored_receipt_not_this_run_funnel"
    assert result["counts"]["published_receipt_decision_id"] is not None
    assert result["counts"]["published_receipt_frozen_at"] is not None
    assert result["counts"]["pending_positions"] == 1
    assert result["counts"]["pending_singles"] == 1
    assert result["counts"]["paper_single_picks"] == 1
    performance = json.loads(Path(result["performance"]).read_text())
    assert performance["settled_positions"] == 0
    assert performance["pending_positions"] == 1
    assert performance["pending_singles"] == 1
    assert performance["paper_committed_units"] == 1.0


def test_multiple_roi_qualified_selections_in_one_game_do_not_force_singles(tmp_path):
    rows = [
        forecast(1, market="moneyline", selection="home"),
        forecast(1, market="total", selection="under"),
    ]
    bands = {
        row["forecast_id"]: {
            "market": row["market"],
            "period": row["period"],
            "candidate_pick_count": 2,
            "historical_pick_count": 6,
            "wins": 6,
            "losses": 0,
            "pushes": 0,
            "observed_roi": 0.8,
            "adjusted_roi": 0.2,
            "qualifies": True,
        }
        for row in rows
    }
    for row in rows:
        row["individual_pick_roi_band"] = bands[row["forecast_id"]]
    paper_filter = {
        "candidate_pick_count": 2,
        "qualifying_pick_count": 2,
        "qualifying_band_count": 2,
        "historical_unique_pick_count": 12,
        "candidate_band_details": bands,
        "status": "applied",
    }
    market_report = report(rows)
    market_report["accas"].update(
        paper_results=[],
        paper_single_picks=rows,
        paper_pick_filter=paper_filter,
    )

    result = publish(tmp_path, Store([game(1)]), market_report)

    assert result["ticket_receipt"] is None
    assert result["counts"]["published_singles"] == 0
    ticket_text = Path(result["ticket_text"]).read_text()
    assert (
        "NO MULTI-LEG PAPER ACCA — 2 of 2 candidate picks passed individual-pick ROI; "
        "only 1 distinct game qualifies; 2 are required."
    ) in ticket_text


def test_single_ticket_does_not_bypass_non_sample_eligibility_gates(tmp_path):
    row = forecast(
        1,
        eligible=False,
        reasons=["below_calibrated_probability_floor"],
    )
    band = {
        "market": "moneyline",
        "period": "full_game",
        "candidate_pick_count": 1,
        "historical_pick_count": 6,
        "observed_roi": 0.8,
        "adjusted_roi": 0.2,
        "qualifies": True,
    }
    row["individual_pick_roi_band"] = band
    market_report = report([row])
    market_report["accas"].update(
        paper_results=[],
        paper_single_picks=[row],
        paper_pick_filter={
            "candidate_band_details": {row["forecast_id"]: band},
            "candidate_pick_count": 1,
            "qualifying_pick_count": 1,
        },
    )

    result = publish(tmp_path, Store([game(1)]), market_report)

    assert result["ticket_receipt"] is None
    assert result["counts"]["published_singles"] == 0
    assert "eligibility/price evidence could not be frozen as a single" in Path(
        result["ticket_text"]
    ).read_text()


def test_paper_single_settles_at_single_odds_and_keeps_write_once_receipt(tmp_path):
    first_pick = forecast(1)
    first_band = {
        "market": "moneyline",
        "period": "full_game",
        "probability_band": "0.60-<0.70",
        "individual_odds_band": "1.50-<2.00",
        "candidate_pick_count": 1,
        "historical_pick_count": 6,
        "wins": 6,
        "losses": 0,
        "pushes": 0,
        "observed_roi": 0.8,
        "adjusted_roi": 0.2,
        "qualifies": True,
    }
    first_filter = {
        "candidate_pick_count": 1,
        "qualifying_pick_count": 1,
        "qualifying_band_count": 1,
        "historical_unique_pick_count": 6,
        "candidate_band_details": {first_pick["forecast_id"]: first_band},
        "status": "applied",
    }
    first_pick["individual_pick_roi_band"] = first_band
    first_report = report([first_pick])
    first_report["accas"].update(
        paper_results=[],
        paper_single_picks=[first_pick],
        paper_pick_filter=first_filter,
    )

    first = publish(tmp_path, Store([game(1)]), first_report, run_id="single-first")
    receipt_path = Path(first["ticket_receipt"])
    frozen_bytes = receipt_path.read_bytes()
    pending = json.loads(Path(first["performance"]).read_text())
    assert pending["pending_singles"] == 1
    assert pending["pending_positions"] == 1
    assert pending["settled_accas"] == 0
    assert pending["paper_committed_units"] == 1.0

    replacement_pick = forecast(2)
    replacement_pick["individual_pick_roi_band"] = first_band
    replacement_report = report([replacement_pick])
    replacement_report["accas"].update(
        paper_results=[],
        paper_single_picks=[replacement_pick],
        paper_pick_filter=first_filter,
    )
    settled = publish_operator_reports(
        Store([game(1, home_score=110, away_score=100), game(2)]),
        League.NBA,
        replacement_report,
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T23:00:00Z",
        run_id="single-replacement-must-not-rotate",
    )

    assert receipt_path.read_bytes() == frozen_bytes
    performance = json.loads(Path(settled["performance"]).read_text())
    assert performance["settled_singles"] == 1
    assert performance["settled_positions"] == 1
    assert performance["settled_accas"] == 0
    assert performance["wins"] == 1
    assert performance["profit_units"] == pytest.approx(0.8)
    assert performance["roi"] == pytest.approx(0.8)
    assert performance["settled_stake_units"] == 1.0
    assert performance["paper_bank_units"] == pytest.approx(100.8)
    assert performance["paper_committed_units"] == 0.0
    assert performance["selected_leg_brier_score"] == pytest.approx((0.62 - 1) ** 2)
    daily = performance["history"][0]
    assert [position["ticket_type"] for position in daily["positions"]] == ["single"]
    assert daily["positions"][0]["grade_status"] == "win"
    assert daily["positions"][0]["profit_units"] == pytest.approx(0.8)
    ticket_text = Path(settled["ticket_text"]).read_text()
    assert "[PAPER SINGLE #1]" in ticket_text
    assert "· ✅ WIN" in ticket_text
    assert "Home 1 vs Away 1" in ticket_text
    performance_text = Path(settled["performance_text"]).read_text()
    record_line = next(line for line in performance_text.splitlines() if line.startswith("RECORD"))
    bet_day_line = next(
        line for line in performance_text.splitlines() if line.startswith("  2026-11-07")
    )
    assert "✅ WIN 1W" in record_line and "❌ LOSS" not in record_line
    assert "➖ PUSH" not in record_line
    assert "✅ WIN 1W" in bet_day_line and "❌ LOSS" not in bet_day_line
    assert "➖ PUSH" not in bet_day_line


def test_provisional_sample_only_acca_is_frozen_as_labeled_paper_evidence(tmp_path):
    provisional = forecast(
        1,
        eligible=False,
        reasons=["insufficient_walk_forward_samples"],
        calibration_n=4,
    )
    strict = forecast(2)
    ticket = acca([provisional, strict])
    ticket.update(
        provisional_sample_gate_bypassed=True,
        provisional_leg_count=1,
        ranking_status="paper_only_provisional_sample_gate_bypassed",
    )
    band_details = {
        "league": "NBA",
        "market": "moneyline",
        "period": "full_game",
        "model": "provider-history",
        "probability_band": "0.60-<0.70",
        "individual_odds_band": "1.50-<2.00",
        "candidate_pick_count": 2,
        "historical_pick_count": 30,
        "wins": 18,
        "losses": 12,
        "pushes": 0,
        "observed_roi": 0.12,
        "recency_weighted_roi": 0.10,
        "parent_roi": 0.03,
        "adjusted_roi": 0.09,
        "qualifies": True,
    }
    pick_filter = {
        "policy": "adaptive_recency_weighted_positive_individual_pick_roi_bands",
        "history_source": "settled_pick_audit",
        "performance_basis": "settled_individual_picks_only_not_acca_outcomes",
        "candidate_pick_count": 2,
        "candidate_band_count": 1,
        "qualifying_pick_count": 2,
        "qualifying_band_count": 1,
        "historical_unique_pick_count": 30,
        "candidate_band_details": {
            "forecast-1-moneyline-home": band_details,
            "forecast-2-moneyline-home": band_details,
        },
        "bands": [band_details],
        "status": "applied",
    }
    ticket["individual_pick_filter"] = pick_filter
    market_report = report([provisional, strict], [ticket])
    market_report["accas"].update(
        requested_legs=2,
        results=[],
        strict_results=[],
        paper_results=[ticket],
        paper_pick_filter=pick_filter,
    )

    result = publish(
        tmp_path,
        Store([game(1), game(2)]),
        market_report,
    )
    receipt = json.loads(Path(result["ticket_receipt"]).read_text())
    frozen_acca = receipt["accas"][0]
    assert frozen_acca["paper_only"] is True
    assert frozen_acca["provisional_sample_gate_bypassed"] is True
    assert frozen_acca["provisional_leg_count"] == 1
    assert frozen_acca["ranking_status"] == "paper_only_provisional_sample_gate_bypassed"
    assert frozen_acca["individual_pick_filter"] == pick_filter
    assert frozen_acca["legs"][0]["calibration"]["n"] == 4
    assert result["candidate_funnel"]["paper_pick_filter"] == pick_filter
    assert result["candidate_funnel"]["provisional_sample_only_rows"] == 1
    assert result["candidate_funnel"]["paper_candidate_games"] == 2
    assert result["candidate_funnel"]["paper_accas"] == 1
    assert result["candidate_funnel"]["strict_accas"] == 0

    ticket_text = Path(result["ticket_text"]).read_text()
    assert "PROVISIONAL SAMPLE GATE" in ticket_text
    assert (
        "Individual-pick ROI policy: 2/2 eligible candidates qualify across 1 positive "
        "bands; 30 unique settled picks · status=applied."
    ) in ticket_text
    assert (
        "ROI band: NBA moneyline full_game · p 0.60-<0.70 · odds 1.50-<2.00 · "
        "n=30 W-L-P=18-12-0 · ROI +12.0% observed / +9.0% adjusted."
    ) in ticket_text
    assert "PROVISIONAL PAPER ONLY — sample-size gate bypassed" not in ticket_text
    assert "game-1 n=4/?" not in ticket_text


def test_roi_band_history_loads_settled_single_picks_not_acca_performance(tmp_path):
    settled = forecast(1)
    settled["calibrated_probability"] = 0.67
    settled["outcome"] = "win"
    settled["grade_status"] = "win"
    pending = json.loads(json.dumps(forecast(2)))
    pending["calibrated_probability"] = 0.85
    pending["outcome"] = None
    pending["grade_status"] = "pending"
    (tmp_path / "picks_audit_rolling.json").write_text(
        json.dumps({"settled_ledger": [settled, pending]})
    )
    (tmp_path / "auto_tickets_performance.json").write_text(
        json.dumps({"settled_accas": 999, "history": [{"status": "won"}]})
    )

    history = load_settled_pick_history(tmp_path)
    assert history is not None
    assert len(history) == 1
    assert history[0].outcome == "win"
    assert history[0].calibrated_probability == 0.67
    assert history[0].decimal_price == 1.8


def test_one_selection_prints_once_however_many_books_quoted_it(tmp_path):
    """Three books and two prediction surfaces are one bet, not six.

    Measured on the frozen 2026-11-24 EuroLeague card: 48 evidence rows for 18
    selections across 6 fixtures, because each of three books quoted the local
    model's two surfaces (``team_history_empirical`` and the same estimate
    re-entered as ``provider:history_model``) for one selection. The card is
    what a reader counts as bets, and one settled loss read as six.
    """

    rows = []
    for book_name, price in (
        ("bet365.us", 1.55),
        ("Stake.com", 1.56),
        ("BetMGM.us", 1.60),
    ):
        for model in ("team_history_empirical", "provider:history_model"):
            row = forecast(
                1,
                price=price,
                eligible=False,
                reasons=["insufficient_walk_forward_samples"],
                calibration_n=27 if model == "team_history_empirical" else 0,
            )
            row["forecast_id"] = f"forecast-1-{book_name}-{model}"
            row["model"] = model
            row["book"]["book"] = book_name
            rows.append(row)

    result = publish(tmp_path, Store([game(1)]), report(rows))
    text = Path(result["picks_text"]).read_text()

    assert text.count("Home 1 vs Away 1") == 1
    assert "collapsed_observations=6" in text
    assert "books_quoted=3: BetMGM.us, Stake.com, bet365.us" in text
    assert "surfaces=provider:history_model, team_history_empirical" in text
    assert (
        "Logical picks shown: 1 · superseded observations: 0 · "
        "book/model rows collapsed: 5"
    ) in text
    # The surviving line is the calibrated observation of a real quote.
    assert "p=62.0% (raw 60.0%) @1.600 BetMGM.us" in text


def test_the_collapse_never_merges_two_sides_of_one_market(tmp_path):
    """A model disagreeing with itself on side is two facts, not a duplicate."""

    rows = []
    for selection in ("home", "away"):
        row = forecast(1, selection=selection, price=1.8, eligible=False)
        row["forecast_id"] = f"forecast-1-moneyline-{selection}"
        rows.append(row)

    result = publish(tmp_path, Store([game(1)]), report(rows))
    text = Path(result["picks_text"]).read_text()

    assert "MONEYLINE full_game -> HOME" in text
    assert "MONEYLINE full_game -> AWAY" in text
    assert "collapsed_observations" not in text


def test_repeated_observations_render_and_grade_as_one_logical_pick(tmp_path):
    original = forecast(
        1,
        market="total",
        selection="under",
        price=1.8,
        eligible=False,
        reasons=["insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    original["prediction"]["observed_utc"] = "2026-11-07T17:00:00Z"
    first = publish(
        tmp_path,
        Store([game(1)]),
        report([original]),
        run_id="first",
        generated_utc=AS_OF,
    )
    dated_path = Path(first["dated_picks"])

    later = json.loads(json.dumps(original))
    later["forecast_id"] = "forecast-1-total-under-later"
    later["book"]["observed_utc"] = "2026-11-07T17:30:00Z"
    later["book"]["selected_decimal_price"] = 1.95
    later["prediction"]["observed_utc"] = "2026-11-07T17:30:00Z"
    publish(
        tmp_path,
        Store([game(1)]),
        report([later]),
        run_id="second",
        generated_utc="2026-11-07T17:30:00Z",
    )

    archived = json.loads(dated_path.read_text())
    assert len(archived) == 2
    assert {row["forecast_id"] for row in archived} == {
        "forecast-1-total-under",
        "forecast-1-total-under-later",
    }
    text = Path(first["picks_text"]).read_text()
    assert text.count("TOTAL full_game 200 -> UNDER") == 1
    assert "@1.950 Test Book" in text
    assert "@1.800 Test Book" not in text
    assert "archived_revisions=2" in text
    assert "latest_evidence_utc=2026-11-07T17:30:00Z" in text
    assert "Logical picks shown: 1 · superseded observations: 1" in text

    # Once settled, repeated scans must not become extra paper wagers in the
    # rolling audit. The latest pre-tip price is used once; dated JSON keeps both.
    publish_operator_reports(
        Store([game(1, total=180)]),
        League.NBA,
        report([]),
        tmp_path,
        target_date="2026-11-08",
        generated_utc="2026-11-08T01:00:00Z",
        run_id="results-next-day",
    )
    audit = json.loads(Path(first["rolling_audit"]).read_text())
    assert audit["archived_pick_rows"] == 1
    assert audit["archived_evidence_rows"] == 2
    assert audit["superseded_observations"] == 1
    assert audit["eligible_prior_picks"] == 1
    assert audit["settled_picks"] == 1
    assert audit["wins"] == 1
    assert audit["priced_sample"] == 1
    assert audit["profit_units"] == pytest.approx(0.95)
    assert len(audit["ledger"]) == 1
    assert audit["ledger"][0]["forecast_id"] == "forecast-1-total-under-later"
    assert len(json.loads(dated_path.read_text())) == 2


def test_paper_fade_audit_uses_exact_opposite_quotes_only(tmp_path):
    fade_loss = with_quote_evidence(
        forecast(1, price=1.8),
        {"home": 1.8, "away": 2.1, "draw": None, "over": None, "under": None},
    )
    fade_win = with_quote_evidence(
        forecast(2, price=None),
        {"home": None, "away": 2.2, "draw": None, "over": None, "under": None},
    )
    fade_push = with_quote_evidence(
        forecast(3, market="total", selection="over", price=None),
        {"home": None, "away": None, "draw": None, "over": 1.8, "under": 1.95},
    )
    legacy_one_sided = forecast(4, price=1.8)

    result = publish(
        tmp_path,
        Store(
            [
                game(1, home_score=105, away_score=100),
                game(2, home_score=100, away_score=105),
                game(3, total=200),
                game(4, home_score=100, away_score=105),
            ]
        ),
        report([fade_loss, fade_win, fade_push, legacy_one_sided]),
    )
    audit = json.loads(Path(result["rolling_audit"]).read_text())
    fade = audit["fade_audit"]

    assert fade["schema_version"] == "magolide.paper_fade_audit"
    assert fade["paper_only"] is True
    assert fade["selected_price_required"] is False
    assert fade["candidate_sample"] == 4
    assert fade["priced_sample"] == 3
    assert fade["unpriced_sample"] == 1
    assert fade["unpriced_reasons"] == {"opposite_quote_not_preserved": 1}
    assert (fade["wins"], fade["losses"], fade["pushes"]) == (1, 1, 1)
    assert fade["profit_units"] == pytest.approx(0.2)
    assert fade["roi"] == pytest.approx(0.2 / 3)
    assert fade["hit_rate"] == pytest.approx(0.5)
    assert fade["break_even_hit_rate"] == pytest.approx((1 / 2.1 + 1 / 2.2) / 2)
    assert fade["by_market"]["moneyline"]["candidate_sample"] == 3
    assert fade["by_market"]["moneyline"]["priced_sample"] == 2
    assert fade["by_market"]["total"]["pushes"] == 1
    assert fade["by_confidence_band"]["0.60-<0.70"]["priced_sample"] == 3

    # The selected-side ROI remains its existing calculation; the fade sample
    # can include quotes even when the selected-side price is missing.
    assert audit["priced_sample"] == 2
    assert audit["profit_units"] == pytest.approx(-0.2)
    assert audit["roi"] == pytest.approx(-0.1)
    dated_rows = json.loads(Path(result["dated_picks"]).read_text())
    legacy_saved = next(
        row for row in dated_rows if row["forecast_id"] == legacy_one_sided["forecast_id"]
    )
    assert "side_prices" not in legacy_saved["book"]
    legacy_rehydrated = _forecast_from_row(legacy_saved)
    assert legacy_rehydrated.book is not None
    assert legacy_rehydrated.book.prices == {"home": 1.8}

    markdown = Path(result["dated_audit"]).read_text()
    assert "## Paper-only opposite-side fade audit" in markdown
    assert "settled rows with exact opposite quotes: 3/4" in markdown
    assert "Counterfactual fade: **❌ LOSS @ 2.100 away · Test Book**" in markdown
    assert "Counterfactual fade: **not priced (opposite_quote_not_preserved)**" in markdown
    assert "No quote is inferred or historically backfilled" in markdown


def test_spread_displays_use_selected_side_handicap_everywhere(tmp_path):
    row = forecast(1, market="spread", selection="away", price=1.9090909090909092)
    row["line"] = -27.5  # canonical spread line is home-oriented
    row = with_quote_evidence(
        row,
        {
            "home": 1.9090909090909092,
            "away": 1.9090909090909092,
            "draw": None,
            "over": None,
            "under": None,
        },
    )

    assert _selection_label(row) == "SPREAD full_game +27.5 -> AWAY"
    assert _audit_market_selection(row) == "Full-game spread +27.5: Away 1 (away)"

    home_pick = {**row, "selection": "home"}
    assert _selection_label(home_pick) == "SPREAD full_game -27.5 -> HOME"
    assert _audit_market_selection(home_pick) == "Full-game spread -27.5: Home 1 (home)"

    result = publish(
        tmp_path,
        Store([game(1, home_score=76, away_score=44)]),
        report([row]),
    )
    markdown = Path(result["dated_audit"]).read_text()
    assert "❌ LOSS — Full-game spread +27.5: Away 1 (away)" in markdown
    assert "Counterfactual fade: **✅ WIN @ 1.909 Home 1 -27.5 (home) · Test Book**" in markdown


def test_later_exact_quote_hides_stale_unpriced_logical_pick_but_keeps_evidence(tmp_path):
    unpriced = forecast(
        1,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market", "insufficient_walk_forward_samples"],
        calibration_n=4,
    )
    unpriced["forecast_id"] = "forecast-1-before-quote"
    first = publish(
        tmp_path,
        Store([game(1)]),
        report([unpriced]),
        run_id="before-quote",
        generated_utc=AS_OF,
    )
    assert first["unpriced_audit"]["count"] == 1

    priced = forecast(
        1,
        price=1.91,
        eligible=False,
        reasons=["insufficient_walk_forward_samples"],
        calibration_n=4,
    )
    priced["forecast_id"] = "forecast-1-after-quote"
    result = publish(
        tmp_path,
        Store([game(1)]),
        report([priced]),
        run_id="after-quote",
        generated_utc="2026-11-07T17:30:00Z",
    )

    # The original no-price evidence remains immutable in the dated ledger,
    # but the card/audit reflects the later exact quote for the same selection.
    archived = json.loads((tmp_path / f"picks_{DATE}.json").read_text())
    assert {row["forecast_id"] for row in archived} == {
        "forecast-1-before-quote",
        "forecast-1-after-quote",
    }
    text = Path(result["picks_text"]).read_text()
    assert "WATCHLIST — NO MATCHED ODDS\n========================================================================\n  (none)" in text
    assert "@1.910 Test Book" in text
    assert "Logical picks shown: 1 · superseded observations: 1" in text
    assert result["unpriced_audit"]["count"] == 0
    state = json.loads(Path(result["ticket_state"]).read_text())
    assert state["scans"][-1]["unpriced_audit"]["count"] == 0


def test_started_and_settled_games_leave_the_active_pick_sections(tmp_path):
    first = publish(tmp_path, Store([game(1)]), report([forecast(1)]))
    text_path = Path(first["picks_text"])

    publish_operator_reports(
        Store([game(1)]),
        League.NBA,
        report([]),
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T21:00:00Z",
        run_id="started-no-final",
    )
    text = text_path.read_text()
    started_heading = "IN PROGRESS / AWAITING OFFICIAL RESULT — ARCHIVE ONLY"
    assert "Home 1 vs Away 1" not in text.split(started_heading)[0]
    assert "Home 1 vs Away 1" in text.split(started_heading)[1]
    assert "SETTLED=0" in text

    publish_operator_reports(
        Store([game(1, home_score=105, away_score=100)]),
        League.NBA,
        report([]),
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T22:00:00Z",
        run_id="official-final",
    )
    text = text_path.read_text()
    settled_heading = "SETTLED PICKS — ARCHIVE ONLY"
    assert "Home 1 vs Away 1" not in text.split(settled_heading)[0]
    assert "Home 1 vs Away 1" in text.split(settled_heading)[1]
    assert "grade=✅ WIN" in text.split(settled_heading)[1]
    assert "IN_PROGRESS_OR_AWAITING_RESULT=0 SETTLED=1" in text


def test_unpriced_forecasts_are_audit_only_and_settle_without_paper_stake(tmp_path):
    unpriced = forecast(
        1,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market", "insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    store = Store([game(1)])

    first = publish(tmp_path, store, report([unpriced]))

    assert first["ticket_receipt"] is None
    state = json.loads(Path(first["ticket_state"]).read_text())
    assert state["frozen_by_date"][DATE]["no_bet"] is True
    assert first["no_bet_decision"] is not None
    card = Path(first["ticket_text"]).read_text()
    assert "UNPRICED AUDIT-ONLY SHADOW GROUPS — 0 QUALIFY" in card
    assert "forecast=forecast-1-moneyline-home" not in card
    assert "NO PAPER BET" in card
    audit = json.loads(Path(first["rolling_audit"]).read_text())
    assert audit["pending_picks_total"] == 1
    assert audit["priced_sample"] == 0
    assert audit["settled_ledger"] == []
    performance = json.loads(Path(first["performance"]).read_text())
    assert performance["pending_positions"] == 0
    assert performance["paper_bank_units"] == 100.0

    settled = publish_operator_reports(
        Store([game(1, home_score=105, away_score=100)]),
        League.NBA,
        report([]),
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-08T03:35:03Z",
        run_id="official-final-no-price",
    )

    assert settled["ticket_receipt"] is None
    ticket_text = Path(settled["ticket_text"]).read_text()
    assert "UNPRICED AUDIT-ONLY SHADOW GROUPS — 0 QUALIFY" in ticket_text
    assert "forecast=forecast-1-moneyline-home" not in ticket_text
    settled_records = settled["unpriced_audit"]["candidate_records"]
    assert len(settled_records) == 1
    assert settled_records[0]["candidate_id"] == "forecast-1-moneyline-home"
    assert settled_records[0]["grade_status"] == "win"
    assert settled_records[0]["outcome"] == "win"
    assert settled_records[0]["price"] is None
    assert settled_records[0]["ticket_id"] is None
    assert settled_records[0]["historical_success_decisions"] == 0
    assert settled_records[0]["historical_success_qualifies"] is False
    settled_audit = json.loads(Path(settled["rolling_audit"]).read_text())
    assert settled_audit["settled_picks"] == 1
    assert settled_audit["wins"] == 1
    assert settled_audit["hit_rate"] == 1.0
    assert settled_audit["priced_sample"] == 0
    assert settled_audit["profit_units"] == 0.0
    assert settled_audit["roi"] is None
    assert settled_audit["settled_ledger"][0]["grade_status"] == "win"
    assert settled_audit["settled_ledger"][0]["book"] is None
    performance = json.loads(Path(settled["performance"]).read_text())
    assert performance["settled_positions"] == 0
    assert performance["paper_bank_units"] == 100.0
    assert json.loads(Path(settled["ticket_state"]).read_text())["frozen_by_date"][DATE]["no_bet"] is True


def test_unpriced_matched_market_reports_missing_selected_side_quote(tmp_path):
    row = forecast(
        1,
        price=None,
        eligible=False,
        reasons=["missing_selected_decimal_price", "insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    row = with_quote_evidence(
        row,
        {
            "home": None,
            "away": 1.95,
            "draw": None,
            "over": None,
            "under": None,
        },
        selected_decimal_price=None,
    )

    result = publish(tmp_path, Store([game(1)]), report([row]))

    assert result["ticket_receipt"] is None
    card = Path(result["ticket_text"]).read_text()
    assert "UNPRICED AUDIT-ONLY SHADOW GROUPS — 0 QUALIFY" in card
    assert "Test Book matched; selected-side quote missing" not in card
    assert "1.950" not in card
    state = json.loads(Path(result["ticket_state"]).read_text())
    unpriced_scan = state["scans"][-1]["unpriced_audit"]
    assert unpriced_scan["price_evidence_counts"] == {
        "MATCHED_BUT_SELECTED_PRICE_MISSING": 1
    }
    assert "candidate_records" not in unpriced_scan
    assert (
        result["unpriced_audit"]["candidate_records"][0]["price_state"]
        == "selected_side_quote_missing"
    )
    saved = json.loads(Path(result["dated_picks"]).read_text())[0]
    assert saved["book"]["selected_decimal_price"] is None
    assert saved["book"]["side_prices"]["away"] == 1.95
    assert state["frozen_by_date"][DATE]["no_bet"] is True
    assert result["no_bet_decision"] is not None


def test_unpriced_audit_rows_do_not_enter_a_frozen_priced_ticket(tmp_path):
    priced = [forecast(number) for number in (1, 2, 3)]
    unpriced = forecast(
        4,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market", "insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    # Same fixture, different selections and market: none may be collapsed
    # into a generic fixture-level shadow record.
    unpriced_away = forecast(
        4,
        selection="away",
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market", "insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    unpriced_total = forecast(
        4,
        market="total",
        selection="under",
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market", "insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    ) + seed_historical_success_picks(tmp_path, "total", wins=8, losses=3)
    result = publish(
        tmp_path,
        Store([game(number) for number in (1, 2, 3, 4)] + history_games),
        report([*priced, unpriced, unpriced_away, unpriced_total], [acca(priced)]),
    )

    assert result["ticket_receipt"] is not None
    receipt = json.loads(Path(result["ticket_receipt"]).read_text())
    assert len(receipt["accas"]) == 1
    assert len(receipt["accas"][0]["legs"]) == 3
    assert all(
        leg["forecast_id"] not in {
            unpriced["forecast_id"],
            unpriced_away["forecast_id"],
            unpriced_total["forecast_id"],
        }
        for leg in receipt["accas"][0]["legs"]
    )
    ticket_text = Path(result["ticket_text"]).read_text()
    assert "[PAPER 3-LEG ACCA #1]" in ticket_text
    assert (
        "UNPRICED AUDIT-ONLY SHADOW GROUPS (≥70% HISTORICAL SUCCESS, n>10) — "
        "3 picks in 3 groups (3 ⏳ PENDING; 3 audited)"
    ) in ticket_text
    assert "historical success=72.7% (8/11)" in ticket_text
    assert "SHADOW GROUP 1 — 1 audit-only pick (1 ⏳ PENDING)" in ticket_text
    assert "SHADOW GROUP 2 — 1 audit-only pick (1 ⏳ PENDING)" in ticket_text
    assert "SHADOW GROUP 3 — 1 audit-only pick (1 ⏳ PENDING)" in ticket_text
    assert "forecast=forecast-4-moneyline-home" in ticket_text
    assert "forecast=forecast-4-moneyline-away" in ticket_text
    assert "forecast=forecast-4-total-under" in ticket_text
    state = json.loads(Path(result["ticket_state"]).read_text())
    # Full rows remain in the run result/artifacts, not duplicated into every
    # durable scan-state snapshot.
    records = result["unpriced_audit"]["candidate_records"]
    assert {record["candidate_id"] for record in records} == {
        unpriced["forecast_id"],
        unpriced_away["forecast_id"],
        unpriced_total["forecast_id"],
    }
    assert {record["market"] for record in records} == {"moneyline", "total"}
    assert {record["selection"] for record in records} == {"home", "away", "under"}
    assert all(record["historical_success_rate"] == 0.727273 for record in records)
    assert all(record["historical_success_decisions"] == 11 for record in records)
    assert all(record["historical_success_qualifies"] is True for record in records)
    scan = state["scans"][-1]
    assert "candidate_records" not in scan["unpriced_audit"]
    assert "forecast_ids" not in scan["unpriced_audit"]
    assert scan["unpriced_audit"]["historical_success_qualified_count"] == 3
    group_policy = state["scans"][-1]["unpriced_audit"]["shadow_group_policy"]
    assert group_policy["display_only"] is True
    assert group_policy["max_picks_per_group"] == 3
    assert group_policy["one_pick_per_game"] is True
    assert group_policy["joint_success_rate_calculated"] is False
    assert group_policy["ticket_id"] is None
    assert group_policy["receipt_created"] is False
    assert group_policy["stake_units"] == 0.0
    assert all(record["ticket_id"] is None for record in records)
    assert all(record["ticketable"] is False for record in records)
    assert all(record["stake_units"] == 0.0 for record in records)
    performance = json.loads(Path(result["performance"]).read_text())
    assert performance["pending_positions"] == 1
    assert performance["paper_committed_units"] == 1.0
    assert result["counts"]["current_unpriced_picks"] == 3
    assert result["counts"]["dated_unpriced_audit_picks"] == 3


def test_ncaam_shadow_uses_priced_ineligible_picks_with_odds_and_probability_floors(tmp_path):
    def candidate(number, *, price, probability, raw_probability=0.60, eligible=False, reasons=None):
        row = forecast(
            number,
            price=price,
            eligible=eligible,
            reasons=reasons,
            calibration_n=10 if reasons == ["insufficient_walk_forward_samples"] else 40,
        )
        row["league"] = "NCAA_M"
        row["calibrated_probability"] = probability
        row["raw_probability"] = raw_probability
        if price is not None:
            row = with_quote_evidence(
                row,
                {"home": price, "away": 2.0, "draw": None, "over": None, "under": None},
                selected_decimal_price=price,
            )
        return row

    threshold_candidate = candidate(
        1,
        price=1.30,
        probability=0.70,
        reasons=["insufficient_walk_forward_samples"],
    )
    higher_candidate = candidate(
        2,
        price=2.0,
        probability=0.80,
        reasons=["insufficient_team_specific_history"],
    )
    below_odds_floor = candidate(
        3,
        price=1.29,
        probability=0.90,
        reasons=["insufficient_team_specific_history"],
    )
    below_probability_floor = candidate(
        4,
        price=2.0,
        probability=0.699,
        raw_probability=0.99,
        reasons=["insufficient_team_specific_history"],
    )
    raw_probability_fallback = candidate(
        7,
        price=1.30,
        probability=None,
        raw_probability=0.70,
        reasons=["insufficient_team_specific_history"],
    )
    eligible = candidate(
        5,
        price=1.80,
        probability=0.85,
        eligible=True,
    )
    unpriced = candidate(
        6,
        price=None,
        probability=0.90,
        reasons=["no_exact_bookmaker_market"],
    )

    result = publish_operator_reports(
        Store([]),
        League.NCAA_M,
        report([
            threshold_candidate,
            higher_candidate,
            below_odds_floor,
            below_probability_floor,
            raw_probability_fallback,
            eligible,
            unpriced,
        ]),
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T06:00:00Z",
        run_id="ncaam-priced-ineligible-shadow",
    )

    card = Path(result["ticket_text"]).read_text()
    assert (
        "PRICED-INELIGIBLE AUDIT-ONLY SHADOW GROUPS "
        "(decimal odds ≥1.30; p ≥70%) — 3 picks in 1 group "
        "(3 ⏳ PENDING; 5 exact-priced ineligible audited)"
    ) in card
    assert "selected decimal odds=1.300 Test Book" in card
    assert "p=70.0% (calibrated_probability)" in card
    assert "bucket=CAUTION" in card
    assert f"forecast={threshold_candidate['forecast_id']}" in card
    assert f"forecast={higher_candidate['forecast_id']}" in card
    assert f"forecast={raw_probability_fallback['forecast_id']}" in card
    assert "p=70.0% (raw_probability)" in card
    assert "UNPRICED AUDIT-ONLY SHADOW GROUPS" not in card
    for excluded in (below_odds_floor, below_probability_floor, eligible, unpriced):
        assert f"forecast={excluded['forecast_id']}" not in card

    assert result["ticket_receipt"] is None
    assert result["unpriced_audit"]["count"] == 1
    shadow = result["priced_ineligible_shadow"]
    assert shadow["priced_ineligible_audited_count"] == 5
    assert shadow["qualified_count"] == 3
    assert shadow["minimum_selected_decimal_odds"] == 1.30
    assert shadow["minimum_probability"] == 0.70
    assert {row["candidate_id"] for row in shadow["candidate_records"]} == {
        threshold_candidate["forecast_id"],
        higher_candidate["forecast_id"],
        raw_probability_fallback["forecast_id"],
    }
    assert all(row["acca_eligible"] is False for row in shadow["candidate_records"])
    fallback_record = next(
        row for row in shadow["candidate_records"]
        if row["candidate_id"] == raw_probability_fallback["forecast_id"]
    )
    assert fallback_record["probability"] == 0.70
    assert fallback_record["probability_basis"] == "raw_probability"
    assert all(row["ticketable"] is False for row in shadow["candidate_records"])
    assert all(row["stake_units"] == 0.0 for row in shadow["candidate_records"])

    state = json.loads(Path(result["ticket_state"]).read_text())
    scan_shadow = state["scans"][-1]["priced_ineligible_shadow"]
    assert scan_shadow["qualified_count"] == 3
    assert scan_shadow["shadow_groups"] == [[
        higher_candidate["forecast_id"],
        threshold_candidate["forecast_id"],
        raw_probability_fallback["forecast_id"],
    ]]
    assert state["scans"][-1]["unpriced_audit"]["count"] == 1
    assert state["frozen_by_date"] == {}


def test_qualified_no_price_picks_are_grouped_without_creating_a_ticket(tmp_path):
    history_games = seed_historical_success_picks(
        tmp_path, "moneyline", wins=8, losses=3
    )
    rows = [
        forecast(
            number,
            price=None,
            eligible=False,
            reasons=["no_exact_bookmaker_market"],
            calibration_n=0,
        )
        for number in (5, 6, 7)
    ]
    result = publish(
        tmp_path,
        Store([game(number) for number in (5, 6, 7)] + history_games),
        report(rows),
    )

    assert result["ticket_receipt"] is None
    card = Path(result["ticket_text"]).read_text()
    assert (
        "UNPRICED AUDIT-ONLY SHADOW GROUPS (≥70% HISTORICAL SUCCESS, n>10) — "
        "3 picks in 1 group (3 ⏳ PENDING; 3 audited)"
    ) in card
    assert "SHADOW GROUP 1 — 3 audit-only picks (3 ⏳ PENDING)" in card
    assert card.count("  SHADOW GROUP ") == 1
    assert "Display grouping only: no odds, combined success rate, ticket ID, receipt, or stake" in card
    for row in rows:
        assert f"forecast={row['forecast_id']}" in card

    audit = result["unpriced_audit"]
    assert audit["count"] == 3
    assert audit["historical_success_qualified_count"] == 3
    assert len(audit["candidate_records"]) == 3
    assert all(record["historical_success_qualifies"] is True for record in audit["candidate_records"])
    assert all(record["ticket_id"] is None for record in audit["candidate_records"])
    assert all(record["ticketable"] is False for record in audit["candidate_records"])
    assert all(record["stake_units"] == 0.0 for record in audit["candidate_records"])
    state = json.loads(Path(result["ticket_state"]).read_text())
    assert state["frozen_by_date"] == {}
    performance = json.loads(Path(result["performance"]).read_text())
    assert performance["pending_positions"] == 0
    assert performance["paper_bank_units"] == 100.0


def test_unpriced_success_rate_requires_70_percent_and_more_than_10_decisions(tmp_path):
    cases = [
        ("ten-decisions", 8, 2, 0.8, 10, "insufficient_history"),
        ("low-hit-rate", 7, 4, 0.636364, 11, "below_threshold"),
    ]
    for name, wins, losses, expected_rate, expected_n, expected_status in cases:
        localdata = tmp_path / name
        localdata.mkdir()
        history_games = seed_historical_success_picks(
            localdata, "moneyline", wins=wins, losses=losses
        )
        row = forecast(
            5,
            price=None,
            eligible=False,
            reasons=["no_exact_bookmaker_market"],
            calibration_n=40,
        )
        result = publish(
            localdata,
            Store([game(5), *history_games]),
            report([row]),
            run_id=name,
        )

        record = result["unpriced_audit"]["candidate_records"][0]
        assert record["historical_success_rate"] == expected_rate
        assert record["historical_success_decisions"] == expected_n
        assert record["historical_success_qualifies"] is False
        assert record["historical_success_status"] == expected_status
        assert "0 QUALIFY" in Path(result["ticket_text"]).read_text()
        assert row["forecast_id"] not in Path(result["ticket_text"]).read_text()


def test_prior_dated_picks_are_graded_without_changing_frozen_evidence(tmp_path):
    row = forecast(1)
    first = publish(tmp_path, Store([game(1)]), report([row]))
    dated_path = Path(first["dated_picks"])
    original = json.loads(dated_path.read_text())[0]
    assert original["grade_status"] == "pending"
    frozen_probability = original["calibrated_probability"]
    frozen_price = original["book"]["selected_decimal_price"]

    publish(
        tmp_path,
        Store([game(1, home_score=105, away_score=100)]),
        report([]),
        run_id="results-only",
    )
    graded = json.loads(dated_path.read_text())[0]
    assert graded["grade_status"] == "win"
    assert graded["calibrated_probability"] == frozen_probability
    assert graded["book"]["selected_decimal_price"] == frozen_price
    audit = json.loads(Path(first["rolling_audit"]).read_text())
    assert audit["same_day_rows_excluded"] == 0
    assert audit["same_day_pending_picks"] == 0
    assert audit["same_day_settled_picks"] == 1
    assert audit["eligible_prior_picks"] == 0
    assert audit["settled_picks"] == 1
    assert audit["wins"] == 1
    assert audit["priced_sample"] == 1
    assert audit["profit_units"] == pytest.approx(0.8)
    assert len(audit["settled_ledger"]) == 1
    audit_text = Path(first["dated_audit"]).read_text()
    overall = audit_text.split("## Overall", 1)[1].split("## ", 1)[0]
    assert "- settled picks: 1 (✅ WIN 1)" in overall
    assert "❌ LOSS" not in overall
    assert "➖ PUSH" not in overall
    assert "## Settled picks — official-final audit" in audit_text
    assert "### 2026-11-07: Home 1 vs Away 1 (Final: **105–100**)" in audit_text
    assert "**✅ WIN — Full-game moneyline: Home 1 (home)**" in audit_text
    assert "Expected: **62.0%**" in audit_text
    assert "Price: **1.800 · Test Book**" in audit_text
    assert "Calibration: **n=40**" in audit_text
    assert "p=62.0% (raw 60.0%)" not in audit_text


def test_settled_pick_carries_its_closing_price_without_touching_the_frozen_one(tmp_path):
    """The close arrives with the result, from the store's post-match read of the same book market."""
    row = forecast(1)
    first = publish(tmp_path, Store([game(1)]), report([row]))
    dated_path = Path(first["dated_picks"])
    frozen = json.loads(dated_path.read_text())[0]
    assert "close" not in frozen and frozen["grade_status"] == "pending"

    def closing(home, away, *, pre_match=False, book="Test Book", provider="test-books"):
        return BookSnapshot(
            game_id="game-1", provider=provider, book=book, market=Market.MONEYLINE, period=Period.FULL_GAME,
            observed_utc="2026-11-07T23:50:00Z", pre_match=pre_match, main_line=True,
            home_price_decimal=home, away_price_decimal=away,
        )

    settled = Store(
        [game(1, home_score=105, away_score=100)],
        books={"game-1": [
            closing(1.95, 1.95, pre_match=True),            # only a fallback when no post-match read matches
            closing(1.72, 2.20, provider="some-other-feed"),  # another provider's quote is not ours
            closing(1.75, 2.15),
        ]},
    )
    second = publish(tmp_path, settled, report([]), run_id="results-only")

    graded = json.loads(dated_path.read_text())[0]
    assert graded["grade_status"] == "win"
    assert graded["book"] == frozen["book"]  # the frozen quote is untouched; the close sits beside it
    assert graded["close"] == {
        "provider": "test-books", "book": "Test Book", "observed_utc": "2026-11-07T23:50:00Z",
        "line": None, "selected_decimal_price": 1.75, "opposite_decimal_price": 2.15, "same_line": True,
        "source": "post_match",
    }
    card = Path(second["dated_picks"]).with_suffix(".txt").read_text()
    assert "grade=✅ WIN · close=1.750/2.150 · lifecycle=" in card
    # The close is a post-match measurement: it lives on the ledger row and the card,
    # beside the grade, never inside the frozen quote.
    assert set(graded) - set(frozen) == {"close", "outcome", "grade_status"} - set(frozen)


def test_a_settled_pick_with_no_post_match_read_still_carries_its_last_pre_tip_close(tmp_path):
    """The provider drops a book's price once the game ends, so most settled picks
    had no close at all and the closing-line panel starved at n=2.

    The last read before tip is the conventional closing reference: it stands in,
    labelled ``last_pre_tip``, and only when it is strictly later than the freeze.
    """

    row = forecast(1)
    first = publish(tmp_path, Store([game(1)]), report([row]))
    dated_path = Path(first["dated_picks"])
    frozen = json.loads(dated_path.read_text())[0]
    assert frozen["book"]["observed_utc"] == "2026-11-07T17:00:00Z"

    def read(observed, home, away):
        return BookSnapshot(
            game_id="game-1", provider="test-books", book="Test Book",
            market=Market.MONEYLINE, period=Period.FULL_GAME,
            observed_utc=observed, pre_match=True, main_line=True,
            home_price_decimal=home, away_price_decimal=away,
        )

    settled = Store(
        [game(1, home_score=105, away_score=100)],
        books={"game-1": [
            read("2026-11-07T17:00:00Z", 1.91, 1.91),  # the freeze itself is not a close
            read("2026-11-07T18:30:00Z", 1.75, 2.20),
            read("2026-11-07T19:30:00Z", 1.62, 2.45),  # latest read before the 20:00 tip
        ]},
    )
    second = publish(tmp_path, settled, report([]), run_id="results-only")

    graded = json.loads(dated_path.read_text())[0]
    assert graded["grade_status"] == "win"
    assert graded["book"] == frozen["book"]  # the frozen quote is untouched
    assert graded["close"] == {
        "provider": "test-books", "book": "Test Book", "observed_utc": "2026-11-07T19:30:00Z",
        "line": None, "selected_decimal_price": 1.62, "opposite_decimal_price": 2.45,
        "same_line": True, "source": "last_pre_tip",
    }
    card = Path(second["dated_picks"]).with_suffix(".txt").read_text()
    assert "grade=✅ WIN · close=1.620/2.450 · lifecycle=" in card


def test_audit_uses_local_day_cutoff_for_previous_slate_pending_rows(tmp_path):
    rows = [forecast(1), forecast(2)]
    first = publish(
        tmp_path,
        Store([game(1, home_score=105, away_score=100), game(2)]),
        report(rows),
    )
    same_day = json.loads(Path(first["rolling_audit"]).read_text())
    assert same_day["same_day_cutoff"] == DATE
    assert same_day["include_same_day_settled"] is True
    assert same_day["eligible_prior_picks"] == 0
    assert same_day["settled_picks"] == 1
    assert same_day["same_day_settled_picks"] == 1
    assert same_day["same_day_pending_picks"] == 1
    assert same_day["same_day_rows_excluded"] == 1
    assert same_day["pending_picks"] == 0
    assert same_day["pending_picks_total"] == 1

    publish_operator_reports(
        Store([game(1, home_score=105, away_score=100), game(2)]),
        League.NBA,
        report([]),
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-08T03:35:03Z",
        run_id="next-local-day-previous-slate",
    )
    next_day = json.loads(Path(first["rolling_audit"]).read_text())
    assert next_day["same_day_cutoff"] == "2026-11-08"
    assert next_day["eligible_prior_picks"] == 2
    assert next_day["settled_picks"] == 1
    assert next_day["same_day_settled_picks"] == 0
    assert next_day["same_day_pending_picks"] == 0
    assert next_day["same_day_rows_excluded"] == 0
    assert next_day["pending_picks"] == 1
    assert next_day["pending_picks_total"] == 1
    assert len(next_day["settled_ledger"]) == 1
    assert len(json.loads(Path(first["dated_picks"]).read_text())) == 2
    audit_text = Path(first["dated_audit"]).read_text()
    assert "**✅ WIN — Full-game moneyline: Home 1 (home)**" in audit_text
    settled_section = audit_text.split("## Settled picks — official-final audit", 1)[1]
    assert "Home 2 vs Away 2" not in settled_section


def test_audit_groups_markets_by_fixture_with_actual_period_scores(tmp_path):
    moneyline = forecast(1)
    h1 = forecast(
        1,
        selection="away",
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
    )
    h1.update(
        {
            "forecast_id": "forecast-1-moneyline-away-H1",
            "period": "H1",
            "model": "team_history_empirical",
            "raw_probability": 0.28,
            "calibrated_probability": 0.31,
        }
    )
    total = forecast(
        1,
        market="total",
        selection="under",
        price=1.909,
        eligible=False,
        reasons=["insufficient_walk_forward_samples"],
        calibration_n=0,
    )
    total.update(
        {
            "line": 200.0,
            "expected_total": 198.0,
            "raw_probability": 0.53,
            "calibrated_probability": 0.53,
        }
    )

    first = publish(
        tmp_path,
        Store([game(1, home_score=105, away_score=100)]),
        report([moneyline, h1, total]),
    )
    audit = json.loads(Path(first["rolling_audit"]).read_text())
    assert audit["settled_picks"] == 3
    assert audit["wins"] == 1
    assert audit["losses"] == 2

    text = Path(first["dated_audit"]).read_text()
    assert text.count("### 2026-11-07: Home 1 vs Away 1") == 1
    assert "(Final: **105–100**)" in text
    assert "**✅ WIN — Full-game moneyline: Home 1 (home)**" in text
    assert "**❌ LOSS — First-half moneyline: Away 1 (away)**" in text
    assert "Actual First-half score: **52.5–50**" in text
    assert "31.0%** calibrated (raw 28.0%)" in text
    assert "**❌ LOSS — Full-game total 200: Under**" in text
    assert "Actual Full-game total: **205**" in text
    assert "Price: **1.909 · Test Book**" in text
    assert "Price: **No exact bookmaker price**" in text


def test_retired_schema_tags_still_load_and_state_adopts_current_tag(tmp_path):
    from forecasting.operator import STATE_SCHEMA, TICKET_SCHEMA, _read_json
    from ingestion.models import schema_matches

    retired = ".v" + "1"  # spelling used by files written before the rename
    assert schema_matches(TICKET_SCHEMA + retired, TICKET_SCHEMA)
    assert schema_matches(TICKET_SCHEMA, TICKET_SCHEMA)
    assert not schema_matches(TICKET_SCHEMA + ".extra", TICKET_SCHEMA)
    assert not schema_matches(None, TICKET_SCHEMA)

    (tmp_path / "auto_tickets_state.json").write_text(
        json.dumps({"schema_version": STATE_SCHEMA + retired, "frozen_by_date": {}, "scans": []})
    )
    assert _load_state(tmp_path)["schema_version"] == STATE_SCHEMA

    # Pick history written before the rename is read back under current names.
    picks = tmp_path / "picks_2026-11-17.json"
    old_model = "provider:espn+team_history_empirical" + "_v" + "1"
    picks.write_text(json.dumps([{"model": old_model, "calibration_version": "provider_prediction"
                                  + "_v" + "2-7fb3e30d878d"}]))
    assert _read_json(picks, []) == [
        {"model": "provider:espn+team_history_empirical",
         "calibration_version": "provider_prediction-7fb3e30d878d"}
    ]


def _unpriced_moneyline(number, probability):
    row = forecast(
        number,
        price=None,
        eligible=False,
        reasons=["no_exact_bookmaker_market"],
        calibration_n=40,
    )
    row["raw_probability"] = probability
    row["calibrated_probability"] = probability
    return row


def _posted_spread(number, *, home_line, model_selection, side_prices):
    row = forecast(
        number,
        market="spread",
        selection=model_selection,
        price=side_prices[model_selection],
        eligible=False,
        reasons=["insufficient_team_specific_history"],
    )
    row["line"] = home_line
    row["calibrated_probability"] = 0.95
    return with_quote_evidence(row, side_prices)


def test_unpriced_moneyline_picks_are_shadow_tracked_against_posted_spreads(tmp_path):
    # Game 1: no moneyline price, but the book posts home -10.5. The model's own
    # spread pick is the underdog (+10.5); the shadow takes the moneyline side.
    rows = [
        _unpriced_moneyline(1, 0.97),
        _posted_spread(
            1,
            home_line=-10.5,
            model_selection="away",
            side_prices={"home": 1.909, "away": 1.952},
        ),
        # Game 2: strong no-price moneyline pick but no posted spread at all.
        _unpriced_moneyline(2, 0.90),
        # Game 3: below the probability floor, never re-expressed.
        _unpriced_moneyline(3, 0.65),
    ]
    first = publish(tmp_path, Store([game(1), game(2), game(3)]), report(rows))

    shadow = first["unpriced_spread_shadow"]
    assert shadow["audit_only"] is True and shadow["stake_units"] == 0.0
    assert shadow["policy"]["model_derived_lines"] is False
    assert shadow["today"]["tracked"] == 1
    assert shadow["today"]["untracked_no_posted_spread"] == 1
    tracked = next(r for r in shadow["candidate_records"] if r["posted_spread"])
    assert tracked["game_id"] == "game-1"
    assert tracked["selection"] == "home"
    assert tracked["selected_line"] == -10.5
    assert tracked["price"] == 1.909
    assert tracked["grade_status"] == "pending"
    untracked = next(r for r in shadow["candidate_records"] if not r["posted_spread"])
    assert untracked["game_id"] == "game-2"
    assert untracked["grade_status"] == "untracked_no_posted_spread"
    assert not any(r["game_id"] == "game-3" for r in shadow["candidate_records"])
    card = Path(first["ticket_text"]).read_text()
    assert "UNPRICED → POSTED-SPREAD SHADOW" in card
    assert "SPREAD full_game -10.5 -> HOME @1.909" in card
    assert "1 qualifying no-price moneyline pick had no posted spread to track." in card
    state = json.loads(Path(first["ticket_state"]).read_text())
    assert "candidate_records" not in state["scans"][-1]["unpriced_spread_shadow"]
    assert json.loads(Path(first["performance"]).read_text())["paper_bank_units"] == 100.0

    # Home wins by 20: the model's +10.5 underdog spread pick loses, so the
    # moneyline side at -10.5 covers and settles at the posted 1.909.
    settled = publish(
        tmp_path,
        Store([
            game(1, home_score=120, away_score=100),
            game(2, home_score=90, away_score=80),
            game(3),
        ]),
        report([]),
        run_id="results",
        generated_utc="2026-11-09T03:00:00Z",
    )
    shadow = settled["unpriced_spread_shadow"]
    tracked = next(r for r in shadow["candidate_records"] if r["posted_spread"])
    assert tracked["grade_status"] == "win"
    assert shadow["rolling"]["wins"] == 1
    assert shadow["rolling"]["losses"] == 0
    assert shadow["rolling"]["untracked_no_posted_spread"] == 1
    assert shadow["rolling"]["units_at_posted_price"] == pytest.approx(0.909)
    card = Path(settled["ticket_text"]).read_text()
    assert "1W-0L-0P (100.0% cover) · +0.91u at posted prices over 1 priced" in card
    assert "SPREAD full_game -10.5 -> HOME @1.909 Test Book · ML p 97.0% · ✅ WIN" in card
    assert json.loads(Path(settled["performance"]).read_text())["paper_bank_units"] == 100.0


def test_derived_spread_lane_issues_future_ticket_with_separate_cover_roi_contract(tmp_path):
    def named_posted_spread(number, *, game_id, scheduled_utc):
        row = _posted_spread(
            number,
            home_line=-4.5,
            model_selection="away",
            side_prices={"home": 1.91, "away": 1.91},
        )
        row.update(
            {
                "game_id": game_id,
                "scheduled_utc": scheduled_utc,
                "forecast_id": f"posted-spread-{game_id}",
            }
        )
        row["book"].update(
            {
                "game_id": game_id,
                "line": -4.5,
                "observed_utc": scheduled_utc.replace("T20:00:00Z", "T17:00:00Z"),
                "price_provenance": "named_book",
                "source_permission": "cleared",
                "operational_validation": "validated",
                "ticket_price_eligible": True,
            }
        )
        return row

    # Seed only settled audit evidence. These records are used for the separate
    # derived contract gate; none can be retroactively issued as a ticket.
    historical_rows = []
    historical_games = []
    for index in range(11):
        game_id = f"derived-history-{index}"
        scheduled_utc = f"2026-10-{20 + index:02d}T20:00:00Z"
        source = _unpriced_moneyline(100 + index, 0.85)
        source.update(
            {
                "game_id": game_id,
                "scheduled_utc": scheduled_utc,
                "forecast_id": f"unpriced-source-{game_id}",
            }
        )
        historical_rows.extend(
            [
                _pick_row(source, "2026-10-20"),
                _pick_row(
                    named_posted_spread(
                        100 + index, game_id=game_id, scheduled_utc=scheduled_utc
                    ),
                    "2026-10-20",
                ),
            ]
        )
        # Home -4.5 covers each result; the native away spread forecast loses,
        # proving the cross-market side is graded from its frozen quoted line.
        historical_games.append(
            game(
                100 + index,
                game_id=game_id,
                scheduled_utc=scheduled_utc,
                home_score=100,
                away_score=90,
            )
        )
    (tmp_path / "picks_2026-10-20.json").write_text(json.dumps(historical_rows))

    source = _unpriced_moneyline(1, 0.90)
    posted = named_posted_spread(
        1, game_id="game-1", scheduled_utc="2026-11-07T20:00:00Z"
    )
    first = publish(
        tmp_path,
        Store([*historical_games, game(1)]),
        report([source, posted]),
        generated_utc="2026-11-07T17:00:00Z",
    )

    assert first["derived_spread_ticket_lane"]["future_only"] is True
    # The qualifying October examples remain audit-only history: this Nov. 7
    # prospective decision is the first possible receipt.
    assert not (tmp_path / "auto_tickets_2026-10-20_decision.json").exists()
    gate = first["derived_spread_ticket_lane"]["history_gate"]
    assert gate["qualifies"] is True
    assert gate["decisions"] == 11
    assert gate["cover_rate"] == 1.0
    assert gate["roi"] > 0
    assert first["ticket_receipt"] is not None
    receipt = json.loads(Path(first["ticket_receipt"]).read_text())
    assert receipt["accas"] == []
    assert len(receipt["singles"]) == 1
    leg = receipt["singles"][0]["legs"][0]
    assert leg["derived_spread"]["contract"] == "unpriced_moneyline_spread"
    assert leg["derived_spread"]["source_moneyline"]["forecast_id"] == source["forecast_id"]
    assert (
        leg["derived_spread"]["source_moneyline"]["frozen_forecast"]["forecast_id"]
        == source["forecast_id"]
    )
    assert leg["derived_spread"]["posted_spread_quote"]["forecast_id"] == posted["forecast_id"]
    assert leg["derived_spread"]["selected_spread_line"] == -4.5
    assert leg["book"]["selected_decimal_price"] == 1.91
    assert "source ML p (not cover p)" in Path(first["ticket_text"]).read_text()

    # Settlement uses the frozen -4.5 home spread, and it never treats the
    # source moneyline probability as a cover-probability Brier observation.
    settled = publish(
        tmp_path,
        Store([*historical_games, game(1, home_score=120, away_score=100)]),
        report([]),
        run_id="settle-derived",
        generated_utc="2026-11-09T03:00:00Z",
    )
    performance = json.loads(Path(settled["performance"]).read_text())
    assert performance["wins"] == 1
    assert performance["paper_bank_units"] == pytest.approx(100.91)
    assert performance["selected_leg_brier_score"] is None

def test_a_frozen_pick_whose_fixture_is_gone_says_so_instead_of_pending(tmp_path):
    """A stale row must not pose as one whose result simply has not arrived.

    EuroLeague's 2026-11-24 card was rewritten through several runs and its last
    three fixtures stayed at ``lifecycle=FROZEN`` / ``grade=PENDING`` while the
    lane's own state reported nothing pending. A missing fixture in the game map
    left the row indistinguishable from a live one; it now names the condition.
    """

    rows = [forecast(1)]
    fixture = game(1, scheduled_utc="2026-11-07T20:00:00Z")
    localdata = tmp_path / "euroleague"

    publish_operator_reports(
        Store([fixture]),
        League.EUROLEAGUE,
        report(rows, [acca(rows)]),
        localdata,
        target_date=DATE,
        generated_utc=FIXTURE_FREEZE_AS_OF,
        run_id="freeze-then-lose-the-fixture",
    )
    second = publish_operator_reports(
        Store([]),
        League.EUROLEAGUE,
        report([], []),
        localdata,
        target_date=DATE,
        generated_utc="2026-11-07T23:30:00Z",
        run_id="fixture-no-longer-in-store",
    )

    card = Path(second["picks_text"]).read_text()
    assert "lifecycle=FROZEN_NO_FIXTURE" in card
    assert "grade=\u23f3 PENDING" in card


def test_slate_window_invariants_isolate_future_date_games_from_today_ticket_window(tmp_path):
    """Future-date fixtures in the store must never move or reopen today's ticket window.

    Guards the Item 5 slate-window policy boundary:
    1. A date with zero today fixtures and only a tomorrow fixture stays
       ``no_slate_game`` (never locks a premature ticket on today's card).
    2. A date whose own fixtures have all already tipped stays
       ``missed_pre_tip_window`` even when tomorrow's fixtures exist (#253).
    3. Per-leg pre-tip refusal rejects a candidate mixing a tipped leg with a
       future-day leg.
    """

    tomorrow_game = game(10, scheduled_utc="2026-11-08T18:00:00Z")
    no_today = publish(
        tmp_path / "no_today",
        Store([tomorrow_game]),
        report([], []),
        run_id="only-tomorrow-in-store",
        generated_utc=TICKET_DECISION_AS_OF,
    )
    assert no_today["ticket_decision"]["status"] == "no_slate_game"
    assert no_today["ticket_receipt"] is None

    tipped_today = game(1, scheduled_utc="2026-11-07T05:30:00Z")
    tomorrow_row = forecast(10)
    tomorrow_row["scheduled_utc"] = tomorrow_game.scheduled_utc
    dead_today = publish(
        tmp_path / "dead_today",
        Store([tipped_today, tomorrow_game]),
        report([forecast(1), tomorrow_row], [acca([forecast(1), tomorrow_row])]),
        run_id="today-tipped-tomorrow-ahead",
        generated_utc=TICKET_DECISION_AS_OF,
    )
    assert dead_today["ticket_decision"]["status"] == "missed_pre_tip_window"
    assert dead_today["ticket_receipt"] is None

    # Per-leg pre-tip refusal still rejects any ticket containing a started leg
    # even while another same-date fixture keeps the ticket window open.
    ahead_today = game(2, scheduled_utc="2026-11-07T20:00:00Z")
    tipped_row = forecast(1)
    tipped_row["scheduled_utc"] = tipped_today.scheduled_utc
    ahead_row = forecast(2)
    mixed = publish(
        tmp_path / "mixed_legs",
        Store([tipped_today, ahead_today, tomorrow_game]),
        report(
            [tipped_row, ahead_row, tomorrow_row],
            [acca([tipped_row, ahead_row, tomorrow_row], acca_id="mixed-started-leg")],
        ),
        run_id="started-leg-with-future-leg",
        generated_utc=TICKET_DECISION_AS_OF,
    )
    assert mixed["ticket_decision"]["status"] == "due"
    assert mixed["ticket_decision"]["candidate_tickets_pre_tip"] == 0
    assert mixed["ticket_receipt"] is None


def test_a_fixture_already_frozen_on_one_date_cannot_be_frozen_again_on_another_date(tmp_path):
    """Cross-day duplicate-freeze guard: one fixture gets at most one immutable freeze."""

    midnight_game = game(1, scheduled_utc="2026-11-08T00:30:00Z")
    first_row = forecast(1, price=1.85)
    first_row["scheduled_utc"] = midnight_game.scheduled_utc
    localdata = tmp_path / "cross_day"

    # First freeze inside tip - 120m (22:30Z..00:30Z) while target_date is 2026-11-07.
    publish_operator_reports(
        Store([midnight_game]),
        League.NBA,
        report([first_row], []),
        localdata,
        target_date="2026-11-07",
        generated_utc="2026-11-07T23:00:00Z",
        run_id="freeze-day-one",
    )

    # Second tick on 2026-11-08 still inside tip - 120m with a drifted price must
    # NOT create a second immutable freeze for the same game_id under 2026-11-08.
    drifted_row = forecast(1, price=2.15)
    drifted_row["scheduled_utc"] = midnight_game.scheduled_utc
    publish_operator_reports(
        Store([midnight_game]),
        League.NBA,
        report([drifted_row], []),
        localdata,
        target_date="2026-11-08",
        generated_utc="2026-11-08T00:05:00Z",
        run_id="freeze-day-two",
    )

    state = json.loads((localdata / "pick_lifecycle_state.json").read_text())
    frozen_dates = [
        date_key
        for date_key, bucket in state["frozen_by_date"].items()
        if midnight_game.game_id in bucket
    ]
    assert frozen_dates == ["2026-11-07"]
    assert (
        state["frozen_by_date"]["2026-11-07"][midnight_game.game_id]["rows"][0]["book"][
            "selected_decimal_price"
        ]
        == 1.85
    )


def test_a_preview_row_is_marked_never_frozen_and_never_a_ticket(tmp_path):
    """Preview fixtures stay visible on picks_today but never freeze or enter tickets.

    Both fixtures sit inside tip - 120m at 22:45Z (target tips 23:30Z, preview
    tips 00:15Z next day). Only the target fixture may freeze at its own
    tip - 120m (21:30Z); the preview row must stay out of picks_{target_date},
    out of every frozen_by_date bucket, and out of ticket candidates even if a
    caller injects a candidate referencing the preview fixture.
    """

    target_game = game(1, scheduled_utc="2026-11-07T23:30:00Z")
    preview_game = game(2, scheduled_utc="2026-11-08T00:15:00Z")

    target_row = forecast(1, price=1.90)
    target_row["scheduled_utc"] = target_game.scheduled_utc
    target_row["preview"] = False

    preview_row = forecast(2, price=2.05)
    preview_row["scheduled_utc"] = preview_game.scheduled_utc
    preview_row["preview"] = True

    preview_acca = acca([target_row, preview_row], acca_id="sneaky-preview-acca")
    localdata = tmp_path / "preview_guard"

    published = publish_operator_reports(
        Store([target_game, preview_game]),
        League.CHINA_WCBA_W,
        report([target_row, preview_row], [preview_acca]),
        localdata,
        target_date=DATE,
        generated_utc="2026-11-07T22:45:00Z",
        run_id="preview-freeze-and-ticket-guard",
    )

    # Preview stays marked on picks_today.json, excluded from dated picks ledger.
    today_rows = json.loads(Path(published["picks_today"]).read_text())
    dated_rows = json.loads(Path(published["dated_picks"]).read_text())
    assert {row["game_id"]: row.get("preview") for row in today_rows} == {
        target_game.game_id: False,
        preview_game.game_id: True,
    }
    assert [row["game_id"] for row in dated_rows] == [target_game.game_id]

    # Only target_game freezes, at its own tip - 120m (21:30Z); no bucket holds preview.
    assert published["pick_freezes"] == 1
    lifecycle_state = json.loads((localdata / "pick_lifecycle_state.json").read_text())
    assert list(lifecycle_state["frozen_by_date"][DATE]) == [target_game.game_id]
    assert (
        lifecycle_state["frozen_by_date"][DATE][target_game.game_id]["decision_cutoff_utc"]
        == "2026-11-07T21:30:00Z"
    )
    assert all(
        preview_game.game_id not in bucket
        for bucket in lifecycle_state["frozen_by_date"].values()
    )

    # Ticket decision records preview exclusion and rejects the preview candidate.
    decision = published["ticket_decision"]
    assert decision["preview_rows_seen"] == 1
    assert decision["preview_rows_excluded_from_tickets"] == 1
    assert decision["candidate_tickets_seen"] == 0
    assert decision["candidate_tickets_pre_tip"] == 0
    assert published["ticket_receipt"] is None


def test_preview_only_pick_card_carries_unmistakable_header_and_never_triggers_pending_recovery(
    tmp_path,
):
    """A preview-only card must state '0 games today · preview of YYYY-MM-DD' unmistakably.

    Covers:
    1. Greece preview-only day with 0 target games and 0 preview forecasts yet
       (corpus ramp) still renders '0 games today · preview of 2026-12-05'.
    2. WNBL 5-month-out preview-only day (2026-06-15 -> 2026-11-18) with a
       forecasted preview row renders the row ONLY in the dedicated PREVIEW ONLY
       section with lifecycle=PREVIEW_ONLY, NEVER matches PENDING_GRADE_RE (so
       adaptive_gate historical recovery never wakes), and leaves dated_picks empty.
    3. Mixed target+preview day keeps today's slate separate from the preview section.
    4. Non-window lanes render zero preview headers or sections.
    """

    from scripts.publish_localdata import PENDING_GRADE_RE, _card_grade_entries

    # 1) Greece: 0 games today, preview of 2026-12-05, no forecast rows yet.
    greece_market = report([], [])
    greece_market["slate_window"] = {
        "mode": "next_fixture_day",
        "target_date": "2026-11-25",
        "window_dates": ["2026-11-25", "2026-12-05"],
        "target_games": 0,
        "preview_date": "2026-12-05",
        "preview_games": 2,
        "next_fixture_date": "2026-12-05",
    }
    greece = publish_operator_reports(
        Store([]),
        League.GREECE_BASKET_LEAGUE,
        greece_market,
        tmp_path / "greece",
        target_date="2026-11-25",
        generated_utc="2026-11-25T10:00:00Z",
        run_id="greece-preview-only-ramp",
    )
    greece_card = Path(greece["picks_text"]).read_text(encoding="utf-8")
    assert (
        "Ma Golide Picks — GREECE_BASKET_LEAGUE 2026-11-25 "
        "(0 games today · preview of 2026-12-05)" in greece_card
    )
    assert "0 games today · preview of 2026-12-05" in greece_card
    assert "PREVIEW ONLY — NEXT FIXTURE DAY (2026-12-05" in greece_card
    assert PENDING_GRADE_RE.search(greece_card) is None
    assert _card_grade_entries(greece_card) == []
    assert greece["pick_freezes"] == 0
    assert greece["ticket_receipt"] is None

    # 2) WNBL: 5-month-out preview (2026-06-15 -> 2026-11-18) with a forecast row.
    wnbl_preview_game = game(1, scheduled_utc="2026-11-18T08:00:00Z")
    wnbl_preview_row = forecast(1, price=1.92)
    wnbl_preview_row["scheduled_utc"] = wnbl_preview_game.scheduled_utc
    wnbl_preview_row["preview"] = True
    wnbl_market = report([wnbl_preview_row], [])
    wnbl_market["slate_window"] = {
        "mode": "next_fixture_day",
        "target_date": "2026-06-15",
        "window_dates": ["2026-06-15", "2026-11-18"],
        "target_games": 0,
        "preview_date": "2026-11-18",
        "preview_games": 1,
        "next_fixture_date": "2026-11-18",
    }
    wnbl = publish_operator_reports(
        Store([wnbl_preview_game]),
        League.AUSTRALIA_WNBL_W,
        wnbl_market,
        tmp_path / "wnbl",
        target_date="2026-06-15",
        generated_utc="2026-06-15T10:00:00Z",
        run_id="wnbl-offseason-preview",
    )
    wnbl_card = Path(wnbl["picks_text"]).read_text(encoding="utf-8")
    assert (
        "Ma Golide Picks — AUSTRALIA_WNBL_W 2026-06-15 "
        "(0 games today · preview of 2026-11-18)" in wnbl_card
    )
    assert "PREVIEW ONLY — NEXT FIXTURE DAY (2026-11-18" in wnbl_card
    assert "lifecycle=PREVIEW_ONLY" in wnbl_card
    assert "grade=PREVIEW (not graded)" in wnbl_card
    assert "Logical picks shown: 0" in wnbl_card
    # Critical red-team invariant: preview rows must never match PENDING_GRADE_RE
    # or create pending entries in publish_localdata / adaptive_gate recovery.
    assert PENDING_GRADE_RE.search(wnbl_card) is None
    assert _card_grade_entries(wnbl_card) == []
    assert json.loads(Path(wnbl["dated_picks"]).read_text()) == []
    assert wnbl["pick_freezes"] == 0

    # 3) Mixed day: 1 target game + 1 preview game keeps today's header distinct.
    mixed_target = game(1, scheduled_utc="2026-11-24T16:00:00Z")
    mixed_preview = game(2, scheduled_utc="2026-11-25T16:00:00Z")
    t_row = forecast(1, price=1.88)
    t_row["scheduled_utc"] = mixed_target.scheduled_utc
    t_row["preview"] = False
    p_row = forecast(2, price=2.05)
    p_row["scheduled_utc"] = mixed_preview.scheduled_utc
    p_row["preview"] = True
    mixed_market = report([t_row, p_row], [])
    mixed_market["slate_window"] = {
        "mode": "next_fixture_day",
        "target_date": "2026-11-24",
        "window_dates": ["2026-11-24", "2026-11-25"],
        "target_games": 1,
        "preview_date": "2026-11-25",
        "preview_games": 1,
        "next_fixture_date": "2026-11-25",
    }
    mixed = publish_operator_reports(
        Store([mixed_target, mixed_preview]),
        League.CHINA_WCBA_W,
        mixed_market,
        tmp_path / "wcba_mixed",
        target_date="2026-11-24",
        generated_utc="2026-11-24T10:00:00Z",
        run_id="wcba-mixed-preview",
    )
    mixed_card = Path(mixed["picks_text"]).read_text(encoding="utf-8")
    assert "Ma Golide Picks — CHINA_WCBA_W 2026-11-24\n" in mixed_card
    assert "0 games today" not in mixed_card
    assert "Slate window: 1 game(s) today · preview of 2026-11-25" in mixed_card
    assert "PREVIEW ONLY — NEXT FIXTURE DAY (2026-11-25" in mixed_card
    assert "lifecycle=PREVIEW_ONLY" in mixed_card

    # 4) Non-window lane (NBA): unchanged header, no Slate window / PREVIEW ONLY block.
    nba = publish(
        tmp_path / "nba_plain",
        Store([game(1)]),
        report([forecast(1)], []),
        run_id="nba-no-preview",
        generated_utc=TICKET_DECISION_AS_OF,
    )
    nba_card = Path(nba["picks_text"]).read_text(encoding="utf-8")
    assert "Slate window:" not in nba_card
    assert "PREVIEW ONLY" not in nba_card


def test_operator_archives_settled_old_pick_freezes_and_reloads_transparently(tmp_path):
    """Settled dates older than PICK_LIFECYCLE_ACTIVE_WINDOW_DAYS move into monthly gzip
    archives while pending or recent dates stay active, and archived freezes remain readable
    and immune from re-freezing."""

    import base64
    import gzip

    from forecasting.operator import (
        PICK_LIFECYCLE_ACTIVE_WINDOW_DAYS,
        _archive_settled_pick_freezes,
        _freeze_due_pick_fixtures,
        _load_pick_freezes,
    )

    assert PICK_LIFECYCLE_ACTIVE_WINDOW_DAYS == 7
    localdata = tmp_path / "ncaa_m"
    localdata.mkdir()

    def _freeze_payload(date: str, game_id: str) -> dict:
        return {
            "schema_version": "magolide.pick_freeze",
            "target_date": date,
            "league": "NCAA_M",
            "game_id": game_id,
            "scheduled_utc": f"{date}T20:00:00Z",
            "decision_cutoff_utc": f"{date}T18:00:00Z",
            "frozen_at": f"{date}T18:05:00Z",
            "rows": [
                {
                    "pick_id": f"p-{game_id}",
                    "forecast_id": f"p-{game_id}",
                    "game_id": game_id,
                    "league": "NCAA_M",
                    "date": date,
                    "scheduled_utc": f"{date}T20:00:00Z",
                    "home": "Team A",
                    "away": "Team B",
                    "market": "moneyline",
                    "period": "full_game",
                    "selection": "home",
                    "raw_probability": 0.65,
                    "calibrated_probability": 0.65,
                }
            ],
        }

    state = {
        "schema_version": "magolide.pick_lifecycle_state",
        "league": "NCAA_M",
        "pending_frozen_games": [["g-old-pending", "2026-11-10T20:00:00Z"]],
        "dated_reports": {
            "2026-11-10": {"frozen_fixtures": 1},
            "2026-11-11": {"frozen_fixtures": 1},
            "2026-11-20": {"frozen_fixtures": 1},
        },
        "frozen_by_date": {
            # 10 days old, still pending -> MUST remain active.
            "2026-11-10": {"g-old-pending": _freeze_payload("2026-11-10", "g-old-pending")},
            # 9 days old, fully settled -> MUST archive into 2026-11 gzip archive.
            "2026-11-11": {"g-old-settled": _freeze_payload("2026-11-11", "g-old-settled")},
            # Current date -> MUST remain active.
            "2026-11-20": {"g-today": _freeze_payload("2026-11-20", "g-today")},
        },
    }

    archived_dates = _archive_settled_pick_freezes(
        localdata, state, league="NCAA_M", anchor_date="2026-11-20"
    )
    assert archived_dates == ["2026-11-11"]
    assert sorted(state["frozen_by_date"]) == ["2026-11-10", "2026-11-20"]

    archive_path = localdata / "picks_lifecycle_archive_2026-11.json"
    assert archive_path.is_file()
    archive_env = json.loads(archive_path.read_text())
    assert archive_env["schema_version"] == "magolide.pick_lifecycle_archive"
    assert archive_env["encoding"] == "gzip+base64"
    archive_frozen = json.loads(
        gzip.decompress(base64.b64decode(archive_env["frozen_by_date_gzip_b64"]))
    )
    assert list(archive_frozen) == ["2026-11-11"]

    # Transparent reload from monthly archive.
    reloaded = _load_pick_freezes(
        state, target_date="2026-11-11", league="NCAA_M", localdata=localdata
    )
    assert list(reloaded) == ["g-old-settled"]

    # Archived fixture cannot be re-frozen into active state.
    mutated_row = dict(
        archive_frozen["2026-11-11"]["g-old-settled"]["rows"][0],
        raw_probability=0.99,
        calibrated_probability=0.99,
    )
    existing = _freeze_due_pick_fixtures(
        localdata,
        lifecycle_state=state,
        target_date="2026-11-11",
        league="NCAA_M",
        rows=[mutated_row],
        generated_utc="2026-11-11T19:00:00Z",
    )
    assert existing["g-old-settled"]["rows"][0]["raw_probability"] == 0.65
    assert "2026-11-11" not in state["frozen_by_date"]


def test_ncaa_w_waits_for_2100_sast_publication_cutoff_before_freezing_tickets(tmp_path):
    """NCAA_W waits until 21:00 SAST (19:00Z / 14:00 ET) instead of locking a
    no-bet at 12:00 or 16:00 SAST hours before US sportsbooks post women's college lines."""

    ncaa_games = [
        Game(
            game_id=f"w{number}",
            league=League.NCAA_W,
            season="2026-27",
            scheduled_utc=f"2026-11-07T{20 + number:02d}:00:00Z",
            home_team_id=f"h{number}",
            away_team_id=f"a{number}",
            home_name=f"Home {number}",
            away_name=f"Away {number}",
            status=GameStatus.SCHEDULED,
        )
        for number in (1, 2, 3)
    ]
    ncaa_rows = [
        {
            **forecast(number, price=None, eligible=False, reasons=["no_exact_bookmaker_market"]),
            "game_id": f"w{number}",
            "league": "NCAA_W",
            "scheduled_utc": f"2026-11-07T{20 + number:02d}:00:00Z",
        }
        for number in (1, 2, 3)
    ]
    # At 16:15 SAST (14:15Z), NCAA_W must stay pending instead of freezing no-bet.
    afternoon_early = publish_operator_reports(
        Store(ncaa_games),
        League.NCAA_W,
        {**report(ncaa_rows, []), "league": "NCAA_W", "generated_utc": "2026-11-07T14:15:00Z"},
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T14:15:00Z",
        run_id="ncaa-w-early",
        slate_timezone_name="America/New_York",
    )
    assert afternoon_early["ticket_receipt"] is None
    assert afternoon_early["ticket_decision"]["status"] == "pending_cutoff"
    assert (
        afternoon_early["ticket_decision"]["policy"]
        == "2100_sast_or_first_slate_tip_minus_120_minutes"
    )
    assert afternoon_early["ticket_decision"]["publication_local_time"] == "21:00"
    assert afternoon_early["ticket_decision"]["planned_cutoff_utc"] == "2026-11-07T19:00:00Z"
    assert "21:00 SAST publication" in Path(afternoon_early["ticket_text"]).read_text()

    # At 21:05 SAST (19:05Z), afternoon ET DraftKings prices have arrived and freeze cleanly.
    priced_rows = [
        {
            **forecast(number, price=1.85),
            "game_id": f"w{number}",
            "league": "NCAA_W",
            "scheduled_utc": f"2026-11-07T{20 + number:02d}:00:00Z",
        }
        for number in (1, 2, 3)
    ]
    evening = publish_operator_reports(
        Store(ncaa_games),
        League.NCAA_W,
        {
            **report(priced_rows, [acca(priced_rows, acca_id="ncaa-w-evening")]),
            "league": "NCAA_W",
            "generated_utc": "2026-11-07T19:05:00Z",
        },
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T19:05:00Z",
        run_id="ncaa-w-evening",
        slate_timezone_name="America/New_York",
    )
    receipt = json.loads(Path(evening["ticket_receipt"]).read_text())
    assert receipt["decision_id"] == "ncaa-w-evening"
    assert receipt["ticket_decision"]["status"] == "due"
    assert len(receipt["accas"]) == 1


def test_nba_g_league_waits_for_the_safety_cutoff_before_freezing_tickets(tmp_path):
    """G League has no fixed publication hour. On 2026-12-05 the 12:00 SAST rule
    froze a no-bet at 10:46Z with zero priced candidates; the lane's first
    BetExplorer aggregate price joined at 19:47Z, inside the pre-tip window, and
    the 01:45Z scan then found one ROI-qualified selection that the closed date
    could no longer publish. The decision must wait for tip - 120m."""

    g_league_games = [
        Game(
            game_id=f"g{number}",
            league=League.NBA_G_LEAGUE,
            season="2026-27",
            scheduled_utc=f"2026-11-07T{20 + number:02d}:30:00Z",
            home_team_id=f"h{number}",
            away_team_id=f"a{number}",
            home_name=f"Home {number}",
            away_name=f"Away {number}",
            status=GameStatus.SCHEDULED,
        )
        for number in (1, 2, 3)
    ]
    g_league_rows = [
        {
            **forecast(number, price=None, eligible=False, reasons=["no_exact_bookmaker_market"]),
            "game_id": f"g{number}",
            "league": "NBA_G_LEAGUE",
            "scheduled_utc": f"2026-11-07T{20 + number:02d}:30:00Z",
        }
        for number in (1, 2, 3)
    ]
    # At 12:47 SAST (10:47Z) -- the exact minute the old rule locked the date --
    # an unpriced G League slate must stay pending, not freeze a no-bet.
    midday = publish_operator_reports(
        Store(g_league_games),
        League.NBA_G_LEAGUE,
        {
            **report(g_league_rows, []),
            "league": "NBA_G_LEAGUE",
            "generated_utc": "2026-11-07T10:47:00Z",
        },
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T10:47:00Z",
        run_id="g-league-midday",
        slate_timezone_name="America/New_York",
    )
    assert midday["ticket_receipt"] is None
    decision = midday["ticket_decision"]
    assert decision["status"] == "pending_cutoff"
    assert decision["policy"] == "first_slate_tip_minus_120_minutes"
    assert decision["publication_local_time"] is None
    assert decision["publication_cutoff_utc"] is None
    assert decision["pre_tip_safety_cutoff_utc"] == "2026-11-07T19:30:00Z"
    assert decision["planned_cutoff_utc"] == "2026-11-07T19:30:00Z"
    midday_text = Path(midday["ticket_text"]).read_text()
    assert "pre-tip safety cutoff, no fixed publication hour:" in midday_text
    assert "SAST publication:" not in midday_text
    assert "frozen_no_bet" not in Path(midday["ticket_state"]).read_text()

    # At 19:47Z (22:47 SAST), inside the pre-tip window, the first aggregate
    # prices have joined and the decision is due: a qualifying acca freezes.
    priced_rows = [
        {
            **forecast(number, price=1.83),
            "game_id": f"g{number}",
            "league": "NBA_G_LEAGUE",
            "scheduled_utc": f"2026-11-07T{20 + number:02d}:30:00Z",
        }
        for number in (1, 2, 3)
    ]
    evening = publish_operator_reports(
        Store(g_league_games),
        League.NBA_G_LEAGUE,
        {
            **report(priced_rows, [acca(priced_rows, acca_id="g-league-evening")]),
            "league": "NBA_G_LEAGUE",
            "generated_utc": "2026-11-07T19:47:00Z",
        },
        tmp_path,
        target_date=DATE,
        generated_utc="2026-11-07T19:47:00Z",
        run_id="g-league-evening",
        slate_timezone_name="America/New_York",
    )
    receipt = json.loads(Path(evening["ticket_receipt"]).read_text())
    assert receipt["decision_id"] == "g-league-evening"
    assert receipt["ticket_decision"]["status"] == "due"
    assert receipt["ticket_decision"]["planned_cutoff_utc"] == "2026-11-07T19:30:00Z"
    assert len(receipt["accas"]) == 1


def test_midday_leagues_keep_the_publication_cutoff_policy_labels():
    from forecasting.operator import (
        PRE_TIP_SAFETY_WINDOW_TICKET_DECISION_POLICY,
        TICKET_DECISION_POLICY,
        NCAA_W_TICKET_DECISION_POLICY,
        _ticket_decision_policy,
        _ticket_publication_local_time,
    )
    from ingestion.league_registry import league_spec

    assert _ticket_publication_local_time(League.NBA) == time(hour=12)
    assert _ticket_decision_policy(League.NBA) == TICKET_DECISION_POLICY
    assert _ticket_publication_local_time(League.NCAA_W) == time(hour=21)
    assert _ticket_decision_policy(League.NCAA_W) == NCAA_W_TICKET_DECISION_POLICY
    assert _ticket_publication_local_time(League.NBA_G_LEAGUE) is None
    assert (
        _ticket_decision_policy(League.NBA_G_LEAGUE)
        == PRE_TIP_SAFETY_WINDOW_TICKET_DECISION_POLICY
    )
    # The receipt label is derived from the registry, never from a second table.
    for league in (League.NBA, League.NCAA_W, League.NBA_G_LEAGUE, League.CBA):
        assert _ticket_decision_policy(league) == league_spec(league).ticket_decision_policy
    assert league_spec(League.NBA).ticket_decision_policy == (
        "1200_sast_or_first_slate_tip_minus_120_minutes"
    )
    assert league_spec(League.NCAA_W).ticket_decision_policy == (
        "2100_sast_or_first_slate_tip_minus_120_minutes"
    )
    assert league_spec(League.NBA_G_LEAGUE).ticket_decision_policy == (
        "first_slate_tip_minus_120_minutes"
    )


def test_compacted_spread_preserves_side_prices_for_derived_spread_history():
    """Compacting a frozen spread row where the native model took the underdog
    ('away') must keep book['side_prices'] so _unpriced_spread_shadow_rows and
    _derived_spread_named_quote still recover the favorite's ('home') exact quote."""

    from forecasting.operator import (
        _derived_spread_named_quote,
        _unpriced_spread_shadow_rows,
    )
    from scripts.publish_localdata import _compact_frozen_forecast

    unpriced_ml_fav = {
        "forecast_id": "ml-fav-1",
        "game_id": "w100",
        "league": "NCAA_W",
        "date": "2026-11-22",
        "scheduled_utc": "2026-11-22T20:00:00Z",
        "home": "Minnesota Golden Gophers",
        "away": "Central Michigan Chippewas",
        "market": "moneyline",
        "period": "full_game",
        "selection": "home",
        "line": None,
        "raw_probability": 0.96,
        "calibrated_probability": 0.957,
        "model": "provider:espn",
        "book": None,
        "eligibility": {"acca_eligible": False, "reasons": ["no_exact_bookmaker_market"]},
        "grade_status": "win",
        "outcome": "win",
    }
    spread_underdog_raw = {
        "forecast_id": "sp-dog-1",
        "game_id": "w100",
        "league": "NCAA_W",
        "date": "2026-11-22",
        "scheduled_utc": "2026-11-22T20:00:00Z",
        "home": "Minnesota Golden Gophers",
        "away": "Central Michigan Chippewas",
        "market": "spread",
        "period": "full_game",
        "selection": "away",
        "line": -43.5,
        "raw_probability": 0.62,
        "calibrated_probability": 0.505,
        "model": "team_history_empirical",
        "book": {
            "provider": "espn",
            "book": "DraftKings",
            "observed_utc": "2026-11-22T15:00:00Z",
            "pre_match": True,
            "main_line": True,
            "frozen": True,
            "selected_decimal_price": 1.909,
            "side_prices": {"home": 1.909, "away": 1.909},
            "price_provenance": "named_book",
            "source_permission": "unresolved",
            "operational_validation": "unverified",
            "game_id": "w100",
            "market": "spread",
            "period": "full_game",
            "line": -43.5,
        },
        "eligibility": {"acca_eligible": False, "reasons": ["insufficient_walk_forward_samples"]},
        "grade_status": "loss",
        "outcome": "loss",
    }
    compacted_spread = _compact_frozen_forecast(spread_underdog_raw)
    assert compacted_spread["book"]["side_prices"] == {"home": 1.909, "away": 1.909}

    shadows = _unpriced_spread_shadow_rows([unpriced_ml_fav, compacted_spread])
    assert len(shadows) == 1
    assert shadows[0]["selection"] == "home"
    assert shadows[0]["grade_status"] == "win"
    assert shadows[0]["price"] == 1.909
    quote = _derived_spread_named_quote(shadows[0])
    assert quote is not None
    assert quote["selected_decimal_price"] == 1.909
    assert quote["book"] == "DraftKings"


def test_terminal_no_bet_persists_compact_paper_pick_filter_diagnostics(tmp_path):
    rows = [forecast(number) for number in (1, 2, 3)]
    games = Store([game(number) for number in (1, 2, 3)])
    market_report = report(rows)
    market_report["accas"]["paper_pick_filter"] = {
        "status": "no_book_beating_segment_candidates",
        "history_source": "settled_pick_audit",
        "historical_unique_pick_count": 42,
        "candidate_pool_pick_count": 8,
        "candidate_with_point_in_time_price_count": 8,
        "candidate_positive_expected_value_count": 4,
        "candidate_pick_count": 0,
        "qualifying_pick_count": 0,
        "excluded_worse_than_book_brier_count": 4,
        "segment_book_brier": {
            "NBA:moneyline:full_game:espn:v1": {
                "n": 40,
                "model_brier": 0.245,
                "book_brier": 0.238,
                "brier_delta": 0.007,
                "brier_delta_se": 0.011,
                "required_brier_edge": 0.011,
                "beats_book": False,
            }
        },
        "bands": [{"market": "moneyline"}],
        "candidate_band_details": {"f1": {"qualifies": False}},
    }

    no_bet = publish(
        tmp_path,
        games,
        market_report,
        run_id="no-bet-diagnostics-test",
        generated_utc=TICKET_DECISION_AS_OF,
    )

    frozen_no_bet = no_bet["no_bet_decision"]
    persisted_filter = frozen_no_bet["paper_pick_filter"]
    assert persisted_filter["status"] == "no_book_beating_segment_candidates"
    assert persisted_filter["excluded_worse_than_book_brier_count"] == 4
    assert "segment_book_brier" not in persisted_filter
    assert "bands" not in persisted_filter
    assert "candidate_band_details" not in persisted_filter

    state = json.loads(Path(no_bet["ticket_state"]).read_text())
    assert state["frozen_by_date"][DATE]["no_bet_decision"]["paper_pick_filter"] == persisted_filter

    # Compact per-segment Book-Brier benchmark renders onto auto_tickets_<date>.txt
    # even though segment_book_brier is stripped from persisted state JSON.
    ticket_card_text = Path(no_bet["ticket_text"]).read_text()
    assert "ACTIVE SEGMENT BOOK BRIER" in ticket_card_text
    assert "NBA:moneyline:full_game:espn:v1" in ticket_card_text
    assert "beats_book=no" in ticket_card_text


def test_superseded_twin_display_priority_and_priced_ineligible_exclusion():
    """Patch 3: display collapse keeps eligible/canonical twins and drops superseded twins from shadow."""
    from forecasting.operator import (
        _collapse_display_observations,
        _display_observation_rank,
        _priced_ineligible_rows,
        _priced_ineligible_shadow_candidates,
    )

    canonical_eligible = forecast(1, price=1.85, calibration_n=35, eligible=True)
    canonical_eligible["pick_id"] = "pick-canonical-eligible"
    canonical_eligible["model"] = "team_history_empirical"
    canonical_eligible["price_evidence"] = "NAMED_BOOKMAKER_PRICE"
    canonical_eligible["calibrated_probability"] = 0.75

    # Superseded twin intentionally has larger n, newer timestamp, and higher price
    # to prove eligibility + non-supersession outrank those tie-breakers under max().
    superseded_twin = forecast(
        1,
        price=1.95,
        calibration_n=400,
        eligible=False,
        reasons=["superseded_by_calibration_twin"],
    )
    superseded_twin["pick_id"] = "pick-superseded-twin"
    superseded_twin["model"] = "provider:espn"
    superseded_twin["price_evidence"] = "NAMED_BOOKMAKER_PRICE"
    superseded_twin["calibrated_probability"] = 0.78
    superseded_twin["book"]["observed_utc"] = "2026-11-07T18:30:00Z"

    assert _display_observation_rank(canonical_eligible) > _display_observation_rank(superseded_twin)
    collapsed = _collapse_display_observations([superseded_twin, canonical_eligible])
    assert len(collapsed) == 1
    assert collapsed[0]["pick_id"] == "pick-canonical-eligible"
    assert collapsed[0]["eligibility"]["acca_eligible"] is True

    # Even when canonical twin is ineligible (e.g. probability floor), canonical
    # outranks the superseded twin in display collapse.
    canonical_ineligible = forecast(
        2,
        price=1.80,
        calibration_n=40,
        eligible=False,
        reasons=["below_calibrated_probability_floor"],
    )
    canonical_ineligible["pick_id"] = "pick-canonical-ineligible"
    canonical_ineligible["price_evidence"] = "NAMED_BOOKMAKER_PRICE"
    canonical_ineligible["calibrated_probability"] = 0.72

    superseded_multi_reason = forecast(
        2,
        price=1.95,
        calibration_n=300,
        eligible=False,
        reasons=["below_calibrated_probability_floor", "superseded_by_calibration_twin"],
    )
    superseded_multi_reason["pick_id"] = "pick-superseded-multi"
    superseded_multi_reason["price_evidence"] = "NAMED_BOOKMAKER_PRICE"
    superseded_multi_reason["calibrated_probability"] = 0.76
    superseded_multi_reason["book"]["observed_utc"] = "2026-11-07T19:00:00Z"

    assert _display_observation_rank(canonical_ineligible) > _display_observation_rank(
        superseded_multi_reason
    )
    collapsed_inelig = _collapse_display_observations(
        [superseded_multi_reason, canonical_ineligible]
    )
    assert len(collapsed_inelig) == 1
    assert collapsed_inelig[0]["pick_id"] == "pick-canonical-ineligible"

    # _priced_ineligible_rows and shadow candidates exclude both single-reason
    # and multi-reason superseded twins, keeping only genuine canonical blockers.
    ineligible = _priced_ineligible_rows(
        [canonical_eligible, superseded_twin, canonical_ineligible, superseded_multi_reason]
    )
    assert [row["pick_id"] for row in ineligible] == ["pick-canonical-ineligible"]
    shadow = _priced_ineligible_shadow_candidates(
        [canonical_eligible, superseded_twin, canonical_ineligible, superseded_multi_reason]
    )
    assert [row["pick_id"] for row in shadow] == ["pick-canonical-ineligible"]


def test_eligible_blocked_ev_shadow_renders_and_refreshes_audit_only(tmp_path):
    from datetime import UTC, datetime, timedelta
    from forecasting.operator import (
        _eligible_blocked_shadow_candidates,
        publish_operator_reports,
    )

    tip = datetime(2026, 12, 3, 22, 0, tzinfo=UTC)
    store = Store(
        [
            game(
                1,
                league=League.NBA,
                game_id="g-blocked-1",
                scheduled_utc=tip.strftime("%Y-%m-%dT%H:%M:%SZ"),
            )
        ]
    )

    def _row(pick_id: str, *, prob: float, price: float, eligible: bool, reasons: list[str]):
        return {
            "pick_id": pick_id,
            "forecast_id": pick_id,
            "game_id": "g-blocked-1",
            "league": "NBA",
            "home": "Boston Celtics",
            "away": "New York Knicks",
            "scheduled_utc": tip.strftime("%Y-%m-%dT%H:%M:%SZ"),
            "market": "moneyline" if pick_id != "p-spread" else "spread",
            "period": "full_game",
            "selection": "home",
            "line": None if pick_id != "p-spread" else -3.5,
            "model": "team_history_empirical",
            "model_version": "test",
            "raw_probability": prob,
            "calibrated_probability": prob,
            "bucket": "high_confidence",
            "eligibility": {
                "acca_eligible": eligible,
                "reasons": [] if eligible else ["below_calibrated_probability_floor"],
            },
            "book": {
                "book": "fanduel",
                "provider": "odds_api",
                "selected_decimal_price": price,
                "observed_utc": (tip - timedelta(hours=2)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "pre_match": True,
                "main_line": True,
            },
            "price_evidence": "NAMED_BOOKMAKER_PRICE",
            "paper_roi_band_eligible": not reasons,
            "paper_filter_block_reasons": reasons,
        }

    qualifying_blocked = _row(
        "p-qual-blocked",
        prob=0.64,
        price=1.70,
        eligible=True,
        reasons=["roi_band_negative_weighted_roi"],
    )
    low_prob_blocked = _row(
        "p-low-prob",
        prob=0.58,
        price=1.90,
        eligible=True,
        reasons=["below_min_leg_probability"],
    )
    low_odds_blocked = _row(
        "p-low-odds",
        prob=0.82,
        price=1.25,
        eligible=True,
        reasons=["below_min_leg_odds"],
    )
    neg_ev_blocked = _row(
        "p-neg-ev",
        prob=0.62,
        price=1.55,
        eligible=True,
        reasons=["non_positive_expected_value"],
    )
    ineligible_row = _row(
        "p-inelig",
        prob=0.72,
        price=1.80,
        eligible=False,
        reasons=["roi_band_insufficient_history"],
    )
    passed_row = _row(
        "p-passed",
        prob=0.66,
        price=1.70,
        eligible=True,
        reasons=[],
    )

    shadow = _eligible_blocked_shadow_candidates(
        [
            qualifying_blocked,
            low_prob_blocked,
            low_odds_blocked,
            neg_ev_blocked,
            ineligible_row,
            passed_row,
        ]
    )
    assert [row["pick_id"] for row in shadow] == ["p-qual-blocked"]

    # End-to-end operator publish + historical grade refresh
    localdata = tmp_path / "nba"
    report = {
        "forecasts": [
            {
                **qualifying_blocked,
                "date": "2026-12-03",
                "paper_roi_band": None,
            }
        ],
        "accas": {
            "paper_single_picks": [],
            "paper_results": [],
            "paper_pick_filter": {
                "candidate_pick_count": 1,
                "qualifying_pick_count": 0,
                "candidate_band_details": {
                    "p-qual-blocked": {
                        "qualifies": False,
                        "market": "moneyline",
                        "period": "full_game",
                    }
                },
                "candidate_block_reasons": {
                    "p-qual-blocked": ["roi_band_negative_weighted_roi"]
                },
            },
        },
    }
    pub1 = publish_operator_reports(
        store,
        league=League.NBA,
        market_report=report,
        localdata=localdata,
        target_date="2026-12-03",
        generated_utc="2026-12-03T18:00:00Z",
        run_id="run-1",
    )
    assert pub1["eligible_blocked_shadow"]["qualified_count"] == 1
    assert pub1["eligible_blocked_shadow"]["audit_only"] is True
    assert pub1["eligible_blocked_shadow"]["ticketable"] is False
    assert pub1["eligible_blocked_shadow"]["stake_units"] == 0.0
    card_text = (localdata / "auto_tickets_2026-12-03.txt").read_text()
    assert "ELIGIBLE-BLOCKED +EV AUDIT-ONLY SHADOW" in card_text
    assert "blockers: roi_band_negative_weighted_roi" in card_text
    assert "[⏳ PENDING]" in card_text
    state_json = json.loads((localdata / "auto_tickets_state.json").read_text())
    assert "candidate_records" not in state_json["scans"][-1]["eligible_blocked_shadow"]
    assert "candidate_block_reasons" not in (
        state_json["scans"][-1]["candidate_funnel"].get("paper_pick_filter") or {}
    )

    # Settle the game on the next day and ensure the historical archive card refreshes [WIN].
    store.games[0] = game(
        1,
        league=League.NBA,
        game_id="g-blocked-1",
        scheduled_utc=tip.strftime("%Y-%m-%dT%H:%M:%SZ"),
        home_score=112,
        away_score=101,
    )
    publish_operator_reports(
        store,
        league=League.NBA,
        market_report={"forecasts": [], "accas": {}},
        localdata=localdata,
        target_date="2026-12-04",
        generated_utc="2026-12-04T12:00:00Z",
        run_id="run-2",
    )
    refreshed_card = (localdata / "auto_tickets_2026-12-03.txt").read_text()
    assert "ELIGIBLE-BLOCKED +EV AUDIT-ONLY SHADOW" in refreshed_card
    assert "[✅ WIN]" in refreshed_card


def test_publish_states_the_lane_s_history_against_the_first_forecast_floor(tmp_path):
    """The picks file and history_status.json say how far the lane is from a first forecast."""
    finals = [game(number, home_score=100 + number, away_score=90) for number in range(1, 24)]
    unreconciled = Game(
        game_id="broken",
        league=League.NBA,
        season="2026-27",
        home_team_id="home-broken",
        away_team_id="away-broken",
        home_name="Home",
        away_name="Away",
        scheduled_utc="2026-11-01T20:00:00Z",
        status=GameStatus.FINAL,
        actual=ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=[30.0, 30.0, 30.0, 30.0],
            away_quarters=[20.0, 20.0, 20.0, 20.0],
            home_final=121.0,
            away_final=80.0,
        ),
    )
    ahead = [game(number, scheduled_utc="2026-12-20T08:00:00Z") for number in range(30, 44)]
    publish(tmp_path, Store(finals + [unreconciled] + ahead), report([]))

    status = json.loads((tmp_path / "history_status.json").read_text())
    assert status["reconciled_finals"] == 23  # the totals-only final does not count
    assert (status["min_history_games"], status["min_residual_games"], status["first_forecast_floor"]) == (20, 20, 40)
    assert status["fixtures_known_ahead"] == 14
    assert status["teams_seen"] == 2 * (23 + 1 + 14) and status["teams_with_prior_games"] == 0
    assert "History: 23 of 40 reconciled finals needed before a first forecast · fixtures known ahead: 14 · " in (
        tmp_path / f"picks_{DATE}.txt"
    ).read_text()


def test_history_status_keys_teams_by_name_when_the_lane_stores_no_club_ids():
    """Aggregator-scheduled lanes (Greece, WCBA, WNBL, KBL) store empty team ids; the
    count must follow the model's own team key (canonical name), not collapse to one team."""
    from dataclasses import replace

    from forecasting.operator import _history_status

    clubs = [f"Club {index}" for index in range(1, 11)]
    games = {}
    for number in range(1, 41):  # ten clubs, each home four times and away four times
        played = game(
            number,
            home_score=100 + number,
            away_score=90,
            game_id=f"betexplorer:{number}",
            scheduled_utc=f"2026-10-{(number % 28) + 1:02d}T18:00:00Z",
        )
        played = replace(
            played,
            home_team_id="",
            away_team_id="",
            home_name=clubs[(number - 1) % 10],
            away_name=clubs[number % 10],
        )
        games[played.game_id] = played
    status = _history_status(games, League.GREECE_BASKET_LEAGUE, "2026-12-06T00:00:00Z")
    assert status["reconciled_finals"] == 40 and status["first_forecast_floor"] == 40
    assert status["teams_seen"] == 10 and status["teams_with_prior_games"] == 10
    assert status["team_key"] == "canonical_name"
