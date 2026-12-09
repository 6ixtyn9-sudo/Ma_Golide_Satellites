"""INVERTED vs MODEL over live state: the zero-regression check plus the record comparison.

Runs ``walk_forward`` twice on the current localdata: once with the production
three-card set (EDGE, MODEL, BANKER) and once with INVERTED added. EDGE, MODEL
and BANKER must come out byte-identical -- INVERTED composes from the same
leftovers but claims only into its own ledger, so it cannot move another
card's ticket at any freeze. The two MODEL-rank records (confident vs least
confident claimed edge) are then printed side by side over the whole window.

    python3 scripts/backtest_inverted_model.py [--localdata localdata]
"""

from __future__ import annotations

import argparse
import copy
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from scripts import magolide_ticket as mt  # noqa: E402
from scripts.clv_gate_report import card_badges, card_closes, card_grades  # noqa: E402


def tickets_of(record, key):
    """[(date, freeze, combined, profit, [(game, market, selection, price, edge)])]"""
    out = []
    for r in record:
        for t in r["cards"][key]["tickets"]:
            legs = tuple(
                (leg["game"], leg["market"], leg["selection"], round(leg["price"], 3), round(leg["edge"], 1))
                for leg in t["legs"]
            )
            out.append((r["date"], t["freeze"], round(t["combined"], 6), t["profit"], legs))
    return out


def summary(tickets):
    settled = [t for t in tickets if t[3] is not None]
    won = sum(1 for t in settled if t[3] > 0)
    open_ = len(tickets) - len(settled)
    bank = 100.0 + sum(t[3] for t in settled)
    return len(tickets), len(settled), won, open_, bank


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--localdata", default="localdata")
    args = ap.parse_args()
    localdata = Path(args.localdata)

    rule = mt.Rule()
    pool, implausible = mt.load_pool(
        localdata, card_grades(localdata), probability="calibrated", rule=rule,
        closes=card_closes(localdata), badges=card_badges(localdata),
    )
    print(f"pool dates: {sorted(pool)}  legs: {sum(len(v) for v in pool.values())}  cap-dropped: {implausible}")

    full_cards = tuple(mt.CARDS)
    bare_cards = tuple(c for c in full_cards if c.key != "inverted")
    assert any(c.key == "inverted" for c in full_cards), "INVERTED missing from CARDS"

    mt.CARDS = bare_cards
    try:
        bare = mt.walk_forward(copy.deepcopy(pool), rule)
    finally:
        mt.CARDS = full_cards
    full = mt.walk_forward(copy.deepcopy(pool), rule)

    for key in ("edge", "model", "banker"):
        assert tickets_of(full, key) == tickets_of(bare, key), f"{key} moved -- INVERTED is not read-only"
    print("zero-regression check: EDGE + MODEL + BANKER byte-identical with and without INVERTED  OK")

    print("\n=== records over the full window ===")
    print(f"{'card':9s} {'tickets':>8s} {'settled':>8s} {'won':>5s} {'open':>5s} {'bank':>9s}")
    for key in ("model", "inverted", "banker", "edge"):
        n, settled, won, open_, bank = summary(tickets_of(full, key))
        print(f"{key:9s} {n:8d} {settled:8d} {won:5d} {open_:5d} {bank:9.3f}")

    b = {(d, f): (c, p, legs) for d, f, c, p, legs in tickets_of(full, "model")}
    i = {(d, f): (c, p, legs) for d, f, c, p, legs in tickets_of(full, "inverted")}
    diffs = [k for k in sorted(set(b) | set(i)) if b.get(k) != i.get(k)]
    print(f"\n=== {len(diffs)} freeze slot(s) where MODEL and INVERTED disagree ===")
    for d, f in diffs:
        for label, table in (("model", b), ("inverted", i)):
            if (d, f) in table:
                c, p, legs = table[(d, f)]
                res = "pending" if p is None else f"{p:+.3f}u"
                print(f"  {d} {f:9s} {label:9s} {len(legs)} leg(s) @ {c:.3f}  {res}")
                for game, market, selection, price, edge in legs:
                    print(f"      {game} {market}/{selection} @{price:.3f} edge={edge:+.1f}pp")
            else:
                print(f"  {d} {f:9s} {label:9s} (no ticket)")
        print()


if __name__ == "__main__":
    main()
