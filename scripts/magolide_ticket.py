"""Magolide Auto Ticket: one daily cross-league paper ticket from the eligible legs.

Pool
  Every frozen full-game pick row of the date whose league lane marked it
  ``ELIGIBLE_CLEAN`` (model, price and calibration gates passed, no blockers)
  with a two-sided named-book price at or above ``--min-leg-odds``. The
  per-league ROI-band gate is deliberately not applied: this ticket has its
  own rule, and every parameter of it is printed on the card.

Rule (dynamic)
  edge(leg) = model probability - devigged market probability, in points
              (``clv_pp``; ``--probability raw`` scores the uncalibrated one)
  evidence  = the leg's calibration segment size (``calibration.n``)
  bar(leg)  = a * (BASE + K / sqrt(n))       a thin segment must clear more
  a         = clip(1 - GAIN * recent_leg_ROI, A_MIN, A_MAX)
              recent_leg_ROI is the flat-stake ROI of the last WINDOW legs of
              settled tickets; a stays 1.0 until FEEDBACK_MIN legs settled,
              so the controller cannot react to a handful of lucky days.
  ticket    = legs with edge >= bar, ranked by edge, added while combined
              odds <= MAX_COMBINED, legs < MAX_LEGS, and
              max(leg cutoffs) < min(leg tips): an acca must be placeable
              before its first leg tips with every leg's evidence frozen.
              >= 2 legs: 1u acca.  1 leg: no bet unless ``--allow-singles``.
              0: no bet.  A date's card is written once and then locked: a
              placed ticket is immutable, and later freezes cannot rewrite it.

History is recomputed from the committed evidence on every run (no state
file): the controller for date D uses only tickets from earlier dates and
their card grades, so ``--backfill`` is a walk-forward of this exact rule
(composed, for each date, from every leg frozen that date — the live lane
may lock earlier from fewer legs once an acca is available).
Stdlib only; never raises on empty or partial data.

    python3 scripts/magolide_ticket.py [--localdata localdata] [--write]
    python3 scripts/magolide_ticket.py --backfill
"""

from __future__ import annotations

import argparse
import glob
import json
import math
import os
import sys
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from forecasting.clv import clv_shadow_fields  # noqa: E402
from scripts.clv_gate_report import _pick_line, card_grades  # noqa: E402

TICKET_DIR = "magolide"


@dataclass(frozen=True)
class Rule:
    base_pp: float = 2.0
    evidence_k: float = 10.0
    gain: float = 2.0
    a_min: float = 0.75
    a_max: float = 1.5
    window: int = 50
    feedback_min: int = 30
    max_legs: int = 5
    max_combined: float = 5.0
    min_leg_odds: float = 1.30
    # The per-league lane's own sanity cap (``accas.MAX_CLAIMED_EDGE``): a leg
    # claiming more value than this is blocked there as an implausible edge.
    max_claimed_ev: float = 0.15
    # Off by default: a lone early leg must not lock the day before the
    # evening slates have frozen. ``--allow-singles`` admits a 1-leg ticket.
    allow_singles: bool = False

    def bar(self, leg: dict, a: float) -> float:
        return a * (self.base_pp + self.evidence_k / math.sqrt(max(leg["n"], 1)))


def load_pool(
    localdata: Path, grades: dict, *, probability: str, rule: Rule
) -> tuple[Dict[str, List[dict]], int]:
    """date -> eligible legs (one per game, the highest-edged), with card grades attached.

    Legs claiming more value than ``rule.max_claimed_ev`` are dropped (counted).
    """
    best: Dict[str, Dict[str, dict]] = defaultdict(dict)
    implausible = 0
    for path in sorted(glob.glob(str(localdata / "*" / "pick_lifecycle_state.json"))):
        league = Path(path).parent.name
        for date, games in (json.loads(Path(path).read_text()).get("frozen_by_date") or {}).items():
            for game_id, game in games.items():
                for row in game.get("rows") or []:
                    if row.get("period") != "full_game" or row.get("bucket") != "ELIGIBLE_CLEAN":
                        continue
                    book = row.get("book") or {}
                    price = book.get("selected_decimal_price")
                    if not isinstance(book.get("side_prices"), dict) or not isinstance(price, (int, float)):
                        continue
                    if price < rule.min_leg_odds:
                        continue
                    if probability == "raw" or row.get("calibrated_probability") is None:
                        p = float(row["raw_probability"])
                    else:
                        p = float(row["calibrated_probability"])
                    if p * float(price) - 1.0 > rule.max_claimed_ev:
                        implausible += 1
                        continue
                    fields = {key: row.get(key) for key in ("clv_p_market", "clv_pp")}
                    if fields["clv_p_market"] is None:
                        fields = clv_shadow_fields(row)
                    if fields["clv_p_market"] is None or row.get("raw_probability") is None:
                        continue
                    market, selection = str(row.get("market") or ""), str(row.get("selection") or "")
                    leg = {
                        "league": league, "date": date, "game": game_id,
                        "home": row.get("home"), "away": row.get("away"),
                        "market": market, "selection": selection, "line": row.get("line"),
                        "price": float(price), "book": book.get("book") or book.get("provider"),
                        "p": p, "p_market": fields["clv_p_market"], "edge": (p - fields["clv_p_market"]) * 100.0,
                        "n": int((row.get("calibration") or {}).get("n") or 0),
                        "cutoff": str(game.get("decision_cutoff_utc") or ""),
                        "tip": str(game.get("scheduled_utc") or ""),
                        "grade": grades.get((league, row.get("home"), row.get("away"), market, selection,
                                             _pick_line(row.get("line"), market, selection))),
                    }
                    current = best[date].get(game_id)
                    if current is None or leg["edge"] > current["edge"]:
                        best[date][game_id] = leg
    pool = {date: sorted(legs.values(), key=lambda leg: -leg["edge"]) for date, legs in best.items()}
    return pool, implausible


def compose(legs: List[dict], a: float, rule: Rule):
    """Pick the ticket under the rule. Returns (chosen, combined_odds, cleared_but_skipped)."""
    cleared = [leg for leg in legs if leg["edge"] >= rule.bar(leg, a)]
    chosen: List[dict] = []
    combined = 1.0
    for leg in cleared:
        if len(chosen) >= rule.max_legs:
            break
        if combined * leg["price"] > rule.max_combined:
            continue
        cutoffs = [item["cutoff"] for item in chosen] + [leg["cutoff"]]
        tips = [item["tip"] for item in chosen] + [leg["tip"]]
        if max(cutoffs) >= min(tips):
            continue
        chosen.append(leg)
        combined *= leg["price"]
    return chosen, combined, [leg for leg in cleared if leg not in chosen]


def settle(legs: List[dict], combined: float) -> Optional[float]:
    """Ticket profit in units: None while undecided (no loss yet and some leg ungraded)."""
    if not legs:
        return None
    grades = [leg["grade"] for leg in legs]
    if any(grade == 0.0 for grade in grades):
        return -1.0
    if any(grade is None for grade in grades):
        return None
    return combined - 1.0


def leg_profit(leg: dict) -> Optional[float]:
    """Flat-stake profit of one settled leg in units; None while ungraded."""
    if leg["grade"] is None:
        return None
    return leg["price"] - 1.0 if leg["grade"] == 1.0 else -1.0


def controller_multiplier(leg_profits: List[float], rule: Rule) -> float:
    """a = clip(1 - gain * recent leg ROI); 1.0 until feedback_min legs have settled."""
    if len(leg_profits) < rule.feedback_min:
        return 1.0
    recent = leg_profits[-rule.window:]
    roi = sum(recent) / len(recent)
    return min(rule.a_max, max(rule.a_min, 1.0 - rule.gain * roi))


def walk_forward(pool: Dict[str, List[dict]], rule: Rule) -> List[dict]:
    """Compose every date in order; the controller sees only earlier dates' settled legs."""
    a = 1.0
    leg_profits: List[float] = []
    record: List[dict] = []
    for date in sorted(pool):
        a = controller_multiplier(leg_profits, rule)
        chosen, combined, skipped = compose(pool[date], a, rule)
        if len(chosen) == 1 and not rule.allow_singles:
            skipped, chosen, combined = chosen + skipped, [], 1.0
        profit = settle(chosen, combined)
        record.append({"date": date, "a": a, "legs": chosen, "combined": combined,
                       "profit": profit, "cleared": len(chosen) + len(skipped), "pool": len(pool[date])})
        if profit is not None:
            for leg in chosen:
                leg_profits.append(leg_profit(leg))
    return record


def _leg_line(leg: dict, rule: Rule, a: float) -> str:
    line = _pick_line(leg["line"], leg["market"], leg["selection"])
    shown = f" {line:+g}" if line is not None else ""
    return (f"  [{leg['league']}] {leg['home']} vs {leg['away']} · {leg['market'].upper()} full_game{shown}"
            f" -> {leg['selection'].upper()} · @{leg['price']:.3f} {leg['book']} · p={leg['p'] * 100:.1f}%"
            f" · edge {leg['edge']:+.1f}pp vs bar {rule.bar(leg, a):.1f}pp · evidence n={leg['n']}")


def render(record: List[dict], rule: Rule, *, probability: str, implausible: int = 0) -> str:
    today = record[-1]
    legs, combined = today["legs"], today["combined"]
    settled = [r for r in record if r["profit"] is not None]
    wins = sum(1 for r in settled if r["profit"] > 0)
    bank = 100.0 + sum(r["profit"] for r in settled)
    a = today["a"]
    out = [
        f"MA GOLIDE AUTO TICKET — {today['date']}",
        "=" * 72,
    ]
    if len(legs) >= 2:
        out.append(f"PAPER ACCA — {len(legs)} legs @ {combined:.3f} · stake 1.000u (paper)")
    elif len(legs) == 1:
        out.append(f"PAPER SINGLE — 1 leg @ {combined:.3f} · stake 1.000u (paper)")
    elif today["cleared"] == 1:
        out.append(f"NO PAPER BET — 1 of {today['pool']} eligible leg(s) cleared the bar; an acca needs 2.")
    else:
        out.append(f"NO PAPER BET — 0 of {today['pool']} eligible leg(s) cleared the bar.")
    if today["profit"] is not None:
        out.append(f"RESULT — {'WON' if today['profit'] > 0 else 'LOST'} {today['profit']:+.3f}u")
    out.append("")
    out.append("TICKET LEGS" if legs else "TICKET LEGS — none")
    for leg in legs:
        out.append(_leg_line(leg, rule, a))
    out.append("")
    out.append(f"RULE (dynamic) · edge = model p − devigged market p ({probability}) · bar = a × ({rule.base_pp} + "
               f"{rule.evidence_k}/√n) · a = clip(1 − {rule.gain} × recent leg ROI, {rule.a_min}, {rule.a_max})")
    recent = [leg for r in record if r["profit"] is not None for leg in r["legs"]]
    recent = recent[-rule.window:]
    roi = sum(leg_profit(leg) for leg in recent) / len(recent) if recent else float("nan")
    settled_legs = sum(len(r["legs"]) for r in settled)
    out.append(f"CONTROLLER · a = {a:.2f} · {settled_legs} ticket legs settled (feedback active from {rule.feedback_min})"
               + (f" · last {len(recent)} legs ROI {roi * 100:+.1f}%" if recent else ""))
    out.append("")
    out.append(f"RECORD · {len(settled)} ticket(s) settled: {wins} won / {len(settled) - wins} lost · "
               f"pending {len(record) - len(settled)} · paper bank {bank:.3f}u of 100u")
    out.append("")
    pool_today = today["pool"]
    out.append(f"Pool today: {pool_today} eligible leg(s) across leagues; {today['cleared']} cleared the bar "
               f"(max {rule.max_legs} legs, combined ≤ {rule.max_combined:.2f}, every leg frozen before the earliest tip).")
    out.append(f"Excluded before the pool: leg odds < {rule.min_leg_odds:.2f}, or claimed value > {rule.max_claimed_ev * 100:.0f}% "
               f"(implausible edge, the per-league lane's own cap) — {implausible} such leg(s) across all dates.")
    out.append("Paper only. No real-money stakes or automatic promotion.")
    return "\n".join(out) + "\n"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--localdata", default="localdata")
    parser.add_argument("--date", default=None, help="ticket date (default: latest frozen date)")
    parser.add_argument("--probability", choices=("calibrated", "raw"), default="calibrated")
    parser.add_argument("--base-pp", type=float, default=Rule.base_pp)
    parser.add_argument("--evidence-k", type=float, default=Rule.evidence_k)
    parser.add_argument("--gain", type=float, default=Rule.gain)
    parser.add_argument("--a-min", type=float, default=Rule.a_min)
    parser.add_argument("--a-max", type=float, default=Rule.a_max)
    parser.add_argument("--window", type=int, default=Rule.window)
    parser.add_argument("--feedback-min", type=int, default=Rule.feedback_min)
    parser.add_argument("--max-legs", type=int, default=Rule.max_legs)
    parser.add_argument("--max-combined", type=float, default=Rule.max_combined)
    parser.add_argument("--min-leg-odds", type=float, default=Rule.min_leg_odds)
    parser.add_argument("--max-claimed-ev", type=float, default=Rule.max_claimed_ev)
    parser.add_argument("--allow-singles", action="store_true", help="admit a 1-leg ticket")
    parser.add_argument("--force", action="store_true", help="rewrite an already locked date (audit only)")
    parser.add_argument("--backfill", action="store_true", help="print the walk-forward record for every date")
    parser.add_argument("--write", action="store_true", help="write localdata/magolide/auto_ticket_<date>.txt")
    args = parser.parse_args()
    rule = Rule(base_pp=args.base_pp, evidence_k=args.evidence_k, gain=args.gain, a_min=args.a_min, a_max=args.a_max,
                window=args.window, feedback_min=args.feedback_min, max_legs=args.max_legs,
                max_combined=args.max_combined, min_leg_odds=args.min_leg_odds, max_claimed_ev=args.max_claimed_ev,
                allow_singles=args.allow_singles)
    localdata = Path(args.localdata)
    pool, implausible = load_pool(localdata, card_grades(localdata), probability=args.probability, rule=rule)
    if not pool:
        print("no eligible frozen legs found")
        return
    record = walk_forward(pool, rule)
    if args.backfill:
        print(f"{'date':12s}{'a':>5s}{'pool':>6s}{'clear':>6s}{'legs':>5s}{'combined':>9s}  result")
        for r in record:
            result = "pending" if r["profit"] is None else f"{r['profit']:+.3f}u"
            print(f"{r['date']:12s}{r['a']:5.2f}{r['pool']:6d}{r['cleared']:6d}{len(r['legs']):5d}{r['combined']:9.3f}  {result}")
        settled = [r for r in record if r["profit"] is not None]
        legs = [leg for r in settled for leg in r["legs"]]
        if legs:
            hit = sum(1 for leg in legs if leg["grade"] == 1.0) / len(legs)
            roi = sum(leg_profit(leg) for leg in legs) / len(legs)
            print(f"\n{len(record)} dates · {len(settled)} ticket(s) settled ({sum(1 for r in settled if r['profit'] > 0)} won) · "
                  f"{len(legs)} legs · leg hit {hit * 100:.1f}% · leg ROI {roi * 100:+.1f}% · "
                  f"ticket ROI {sum(r['profit'] for r in settled) / len(settled) * 100:+.1f}% · bank {100 + sum(r['profit'] for r in settled):.3f}u")
        print()
    if args.date is not None:
        record = [r for r in record if r["date"] == args.date]
        if not record:
            print(f"no eligible frozen legs on {args.date}")
            return
    card = render(record, rule, probability=args.probability, implausible=implausible)
    print(card)
    if args.write:
        if os.environ.get("ALLOW_MAGOLIDE_WRITES") != "true":
            sys.exit("refusing to write: set ALLOW_MAGOLIDE_WRITES=true")
        target = localdata / TICKET_DIR / f"auto_ticket_{record[-1]['date']}.txt"
        if target.exists() and not args.force:
            # A placed ticket is immutable: later freezes cannot rewrite the day.
            print(f"locked: {target} already exists (pass --force to re-render for audit)")
            return
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(card, encoding="utf-8")
        print(f"wrote {target}")


if __name__ == "__main__":
    main()
