"""Shadow CLV fields: devig math, None-safety, the freeze contract, publisher retention."""
import pytest

from forecasting.clv import CLV_FIELDS, clv_shadow_fields, devig_two_way
from forecasting.operator import _pick_row
from scripts.publish_localdata import _compact_frozen_forecast

# inv(1.53) / (inv(1.53) + inv(2.60)) = 0.62953995157385
P_153_260 = 1.0 / 1.53 / (1.0 / 1.53 + 1.0 / 2.60)
HOLD_153_260 = 1.0 / 1.53 + 1.0 / 2.60 - 1.0


def _row(market="moneyline", selection="home", **book_overrides):
    """A minimal priced forecast row in the test_operator.py fixture style."""
    book = {
        "provider": "test-books",
        "book": "Test Book",
        "observed_utc": "2026-11-07T17:00:00Z",
        "pre_match": True,
        "main_line": True,
        "frozen": False,
        "selected_decimal_price": 1.53,
        "side_prices": {"home": 1.53, "away": 2.60},
        "line": None,
        **book_overrides,
    }
    return {
        "forecast_id": "forecast-1",
        "game_id": "game-1",
        "league": "NBA",
        "scheduled_utc": "2026-11-07T20:00:00Z",
        "home": "Home 1",
        "away": "Away 1",
        "market": market,
        "period": "full_game",
        "selection": selection,
        "line": None,
        "raw_probability": 0.60,
        "calibrated_probability": 0.62,
        "model": "provider-history",
        "model_version": "test-model",
        "book": book,
    }


def test_devig_two_way():
    assert devig_two_way(1.90, 1.90) == (0.5, pytest.approx(2.0 / 1.90 - 1.0))
    p_market, overround = devig_two_way(1.53, 2.60)
    assert p_market == pytest.approx(P_153_260, abs=1e-12)
    assert overround == pytest.approx(HOLD_153_260, abs=1e-12)
    for unusable in (None, True, 1.0, float("nan")):
        assert devig_two_way(unusable, 1.90) == (None, None)


def test_fields_from_a_two_sided_quote():
    fields = clv_shadow_fields(_row())
    assert fields == {
        "clv_p_market": pytest.approx(P_153_260, abs=1e-12),
        "clv_pp": pytest.approx((0.62 - P_153_260) * 100, abs=1e-9),
        "clv_overround_pp": pytest.approx(HOLD_153_260 * 100, abs=1e-9),
        "clv_quote_age_h": 3.0,  # observed 17:00Z, tip 20:00Z
        "clv_early_pp": None,
        "price_move_pp": None,
    }
    # Falls back to the raw probability, like the pricing path.
    assert clv_shadow_fields({**_row(), "calibrated_probability": None})["clv_pp"] == pytest.approx(
        (0.60 - P_153_260) * 100, abs=1e-9
    )


def test_totals_use_the_over_under_pair():
    fields = clv_shadow_fields(_row(market="total", selection="under", selected_decimal_price=1.91,
                                    side_prices={"over": 1.91, "under": 1.91}))
    assert fields["clv_p_market"] == 0.5


@pytest.mark.parametrize("book", [
    None,
    {"side_prices": None},
    {"side_prices": {"home": 2.0, "away": 2.0, "draw": 4.0}},  # three-way: no two-sided CLV
    {"side_prices": {"home": "expensive", "away": True}},
    {"selected_decimal_price": 0.9, "side_prices": {"home": 0.9, "away": 2.0}},
])
def test_missing_one_sided_or_three_way_quotes_yield_none(book):
    fields = clv_shadow_fields({**_row(), "book": book})
    assert set(fields) == set(CLV_FIELDS) and all(value is None for value in fields.values())


def test_first_half_moneyline_is_three_way_and_has_no_clv():
    assert all(value is None for value in clv_shadow_fields({**_row(), "period": "h1"}).values())


def test_pick_row_freezes_the_fields_without_changing_its_contract():
    row = _pick_row(_row(), "2026-11-07")
    assert (row["grade_status"], row["outcome"], row["paper_only"]) == ("pending", None, True)
    assert row["clv_pp"] == pytest.approx((0.62 - P_153_260) * 100, abs=1e-9)
    unpriced = _pick_row({**_row(), "book": None}, "2026-11-07")
    assert unpriced["price_evidence"] == "UNMATCHED"
    assert all(unpriced[key] is None for key in CLV_FIELDS)


def test_publisher_keeps_the_fields_in_the_compact_snapshot():
    row = _pick_row(_row(), "2026-11-07")
    compact = _compact_frozen_forecast(row)
    assert compact["evidence_schema"] == "magolide.frozen_forecast_evidence.v1"
    assert all(compact[key] == row[key] for key in CLV_FIELDS)


def test_earliest_quote_is_priced_when_the_line_is_unchanged():
    """price_move_pp = devigged implied at freeze minus at the earliest quote (same line)."""
    early = {"early_observed_utc": "2026-11-07T08:00:00Z", "early_line": None,
             "early_side_prices": {"home": 1.48, "away": 2.75}}
    fields = clv_shadow_fields(_row(**early))
    p_open = 1.0 / 1.48 / (1.0 / 1.48 + 1.0 / 2.75)
    assert fields["price_move_pp"] == pytest.approx((P_153_260 - p_open) * 100, abs=1e-9)
    assert fields["price_move_pp"] < 0  # 1.48 -> 1.53: the market moved away from the pick
    assert fields["clv_early_pp"] == pytest.approx((0.62 - p_open) * 100, abs=1e-9)
    # A moved line makes the two quotes different wagers: no move is reported.
    moved = clv_shadow_fields(_row(market="spread", line=-3.5, **{**early, "early_line": -2.5}))
    assert moved["clv_p_market"] is not None
    assert moved["price_move_pp"] is None and moved["clv_early_pp"] is None
    # Only the selected side survives on a legacy row: no two-sided early quote.
    partial = clv_shadow_fields(_row(**{**early, "early_side_prices": {"home": 1.48}}))
    assert partial["price_move_pp"] is None


def test_pick_row_and_publisher_keep_the_earliest_quote():
    row = _pick_row(_row(early_observed_utc="2026-11-07T08:00:00Z", early_line=None,
                         early_side_prices={"home": 1.48, "away": 2.75}), "2026-11-07")
    assert row["clv_early_pp"] is not None and row["price_move_pp"] is not None
    compact = _compact_frozen_forecast(row)
    assert compact["book"]["early_observed_utc"] == "2026-11-07T08:00:00Z"
    assert compact["book"]["early_side_prices"] == {"home": 1.48, "away": 2.75}
    assert all(compact[key] == row[key] for key in CLV_FIELDS)
