"""Shadow closing-line fields frozen onto every pick row.

Derived at freeze from the two-sided ``book.side_prices`` quote already on
the row:

  ``clv_p_market``      devigged market probability of the selected side
  ``clv_pp``            (model probability - ``clv_p_market``) * 100
  ``clv_overround_pp``  book hold in percent
  ``clv_quote_age_h``   hours from ``book.observed_utc`` to ``scheduled_utc``

All are ``None`` without a two-sided quote (first-half moneylines are
three-way). They price, grade, and rank nothing, and no function raises.
"""

from __future__ import annotations

import math
from typing import Any, Dict, Optional

from ingestion.identity import parse_utc
from .types import opposite_selection

CLV_FIELDS = ("clv_p_market", "clv_pp", "clv_overround_pp", "clv_quote_age_h")


def _finite(value: Any) -> Optional[float]:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    number = float(value)
    return number if math.isfinite(number) else None


def devig_two_way(selected_price: Any, opposite_price: Any) -> tuple[Optional[float], Optional[float]]:
    """Multiplicative devig of a two-sided decimal quote -> (p_selected, overround)."""
    selected, opposite = _finite(selected_price), _finite(opposite_price)
    if selected is None or opposite is None or selected <= 1.0 or opposite <= 1.0:
        return None, None
    inv_selected, inv_opposite = 1.0 / selected, 1.0 / opposite
    return inv_selected / (inv_selected + inv_opposite), inv_selected + inv_opposite - 1.0


def model_probability(row: Dict[str, Any]) -> Optional[float]:
    """Calibrated probability, falling back to the raw one (the pricing path's precedence)."""
    for key in ("calibrated_probability", "raw_probability"):
        value = _finite(row.get(key))
        if value is not None and 0.0 <= value <= 1.0:
            return value
    return None


def clv_shadow_fields(row: Dict[str, Any]) -> Dict[str, Any]:
    """Derive the additive CLV fields for one frozen row. Never raises."""
    fields: Dict[str, Any] = dict.fromkeys(CLV_FIELDS)
    try:
        book = row.get("book")
        side_prices = book.get("side_prices") if isinstance(book, dict) else None
        if not isinstance(side_prices, dict):
            return fields
        opposite = opposite_selection(
            str(row.get("market") or ""),
            str(row.get("period") or ""),
            str(row.get("selection") or ""),
            has_draw=side_prices.get("draw") is not None,
        )
        p_market, overround = devig_two_way(book.get("selected_decimal_price"), side_prices.get(opposite))
        if p_market is None:
            return fields
        fields["clv_p_market"] = p_market
        fields["clv_overround_pp"] = overround * 100.0
        probability = model_probability(row)
        if probability is not None:
            fields["clv_pp"] = (probability - p_market) * 100.0
        observed, scheduled = book.get("observed_utc"), row.get("scheduled_utc")
        if observed and scheduled:
            fields["clv_quote_age_h"] = (
                parse_utc(str(scheduled)) - parse_utc(str(observed))
            ).total_seconds() / 3600.0
    except Exception:  # noqa: BLE001 - shadow evidence must never break a freeze
        return dict.fromkeys(CLV_FIELDS)
    return fields
