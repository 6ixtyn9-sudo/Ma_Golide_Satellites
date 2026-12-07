"""A dated ticket card states the bank as of its own date, never a later day's.

On 2026-12-07 the CBA cards for 12-04, 12-05 and 12-06 all printed the live
"CURRENT PAPER BANK (all dates): 101.236 units". Every later tick re-renders a
historical card to refresh its grades, and the header was handed the live
performance, so each dated receipt drifted with the latest tick. The performance
file's own BET-DAYS reconstruction said the bank on those dates was 100.000 /
101.351 / 100.351. Historical cards now print "PAPER BANK AS OF <date>" from the
per-day reconstruction; the current day's card keeps the live line.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from forecasting.operator import _bank_as_of, _render_empty_ticket_scan
from forecasting.operator import publish_operator_reports
from ingestion.models import League
from tests.test_operator import Store, forecast, game, publish, report

BAND = {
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
FILTER = {
    "candidate_pick_count": 1,
    "qualifying_pick_count": 1,
    "qualifying_band_count": 1,
    "historical_unique_pick_count": 6,
    "candidate_band_details": {},
}


def _single_report(number):
    pick = forecast(number)
    pick["individual_pick_roi_band"] = BAND
    market_report = report([pick])
    market_report["accas"].update(
        paper_results=[],
        paper_single_picks=[pick],
        paper_pick_filter={**FILTER, "candidate_band_details": {pick["forecast_id"]: BAND}},
    )
    return market_report


def _bank_lines(text):
    return [line for line in text.splitlines() if "PAPER BANK" in line]


def test_dated_ticket_cards_keep_the_bank_of_their_own_date(tmp_path):
    day1, day2, day3 = "2026-11-07", "2026-11-08", "2026-11-09"
    won = game(1, home_score=110, away_score=100)
    lost = game(2, home_score=90, away_score=100)

    first = publish(tmp_path, Store([game(1)]), _single_report(1), run_id="day-1")
    assert _bank_lines(Path(first["ticket_text"]).read_text()) == [
        "CURRENT PAPER BANK (all dates): 100.000 units · free 99.000 / reserved 1.000"
    ]

    # Day 2: day 1's single won (+0.8); a new single on game 2 is pending.
    second = publish(
        tmp_path,
        Store([won, game(2)]),
        _single_report(2),
        run_id="day-2",
        target_date=day2,
        generated_utc="2026-11-08T10:00:00Z",
    )
    card1 = (tmp_path / f"auto_tickets_{day1}.txt").read_text()
    assert "· ✅ WIN" in card1
    assert _bank_lines(card1) == [
        "PAPER BANK AS OF 2026-11-07 (settled through that date): "
        "100.800 units · free 100.800 / reserved 0.000"
    ]
    assert _bank_lines(Path(second["ticket_text"]).read_text()) == [
        "CURRENT PAPER BANK (all dates): 100.800 units · free 99.800 / reserved 1.000"
    ]

    # Day 3: game 2 lost, so the live bank drops to 99.800. The 11-07 card must
    # not move with it -- that drift was the CBA defect -- and the 11-08 card
    # states its own settled result.
    third = publish_operator_reports(
        Store([won, lost]),
        League.NBA,
        report([]),
        tmp_path,
        target_date=day3,
        generated_utc="2026-11-09T10:00:00Z",
        run_id="day-3",
    )
    performance = json.loads(Path(third["performance"]).read_text())
    assert performance["paper_bank_units"] == pytest.approx(99.8)
    assert _bank_lines((tmp_path / f"auto_tickets_{day1}.txt").read_text()) == [
        "PAPER BANK AS OF 2026-11-07 (settled through that date): "
        "100.800 units · free 100.800 / reserved 0.000"
    ]
    assert _bank_lines((tmp_path / f"auto_tickets_{day2}.txt").read_text()) == [
        "PAPER BANK AS OF 2026-11-08 (settled through that date): "
        "99.800 units · free 99.800 / reserved 0.000"
    ]
    assert _bank_lines((tmp_path / f"auto_tickets_{day3}.txt").read_text()) == [
        "CURRENT PAPER BANK (all dates): 99.800 units · free 99.800 / reserved 0.000"
    ]


def test_bank_as_of_uses_only_that_day_s_results_and_pending_stakes():
    performance = {
        "base_paper_units": 100.0,
        "history": [
            {"date": "2026-12-04", "bank_units": 101.351, "pending_units": 0.0},
            {"date": "2026-12-06", "bank_units": 101.236, "pending_units": 1.0},
        ],
    }

    def assert_as_of(date, bank, reserved):
        as_of = _bank_as_of(performance, date)
        assert as_of["bank"] == pytest.approx(bank)
        assert as_of["reserved"] == pytest.approx(reserved)
        assert as_of["free"] == pytest.approx(bank - reserved)

    assert_as_of("2026-12-03", 100.0, 0.0)  # before the first ticket: the base bank
    assert_as_of("2026-12-04", 101.351, 0.0)  # that day's settled result
    assert_as_of("2026-12-05", 101.351, 0.0)  # no-bet day: previous bank, no 12-06 result
    assert_as_of("2026-12-06", 101.236, 1.0)  # pending stake reserved against the bank
    assert_as_of("2026-12-07", 101.236, 1.0)  # a later day adds nothing of its own
    assert _bank_as_of({"history": []}, "2026-12-07")["bank"] == pytest.approx(100.0)


def test_no_bet_card_renders_the_as_of_line_for_a_past_date():
    text = _render_empty_ticket_scan(
        league=League.NBA,
        target_date="2026-12-05",
        generated_utc="2026-12-07T10:00:00Z",
        performance={
            "paper_bank_units": 101.236,
            "paper_free_units": 101.236,
            "paper_committed_units": 0.0,
            "history": [
                {"date": "2026-12-04", "bank_units": 101.351, "pending_units": 0.0},
                {"date": "2026-12-05", "bank_units": 100.351, "pending_units": 0.0},
                {"date": "2026-12-06", "bank_units": 101.236, "pending_units": 0.0},
            ],
        },
        timezone_name="UTC",
        candidate_funnel={},
        bank_as_of_date="2026-12-05",
    )
    assert _bank_lines(text) == [
        "PAPER BANK AS OF 2026-12-05 (settled through that date): "
        "100.351 units · free 100.351 / reserved 0.000"
    ]
