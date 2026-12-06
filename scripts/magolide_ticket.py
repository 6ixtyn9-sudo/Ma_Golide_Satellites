"""Magolide Auto Ticket: one daily cross-league paper ticket from the eligible legs.

Pool
  Every frozen full-game pick row of the date whose league lane marked it
  ``ELIGIBLE_CLEAN`` (model, price and calibration gates passed, no blockers)
  with a two-sided named-book price at or above ``--min-leg-odds`` and a
  claimed value (``p x price - 1``) within the lane's own ``--max-claimed-ev``
  plausibility cap. The per-league ROI-band gate is not applied.

Selection (dynamic: learned from outcomes, walk-forward, nothing hard-coded)
  A model's *claimed* edge over the market is not evidence until it has come
  true, and in the eligible pool it carries no information: across 321 graded
  legs the realised residual regresses on the claimed edge with slope 0.33
  (SE 0.62), and inside every NCAA_M cell bigger claims did worse. So the
  claimed edge is NOT used to pick legs. What is estimable is each cell's
  (league x market) *class edge*: the residual its legs realise over the
  market on average. From the graded legs of EARLIER dates only,

      class edge  = mean(outcome - market p), with its standard error
      believed    = class edge x tau^2 / (tau^2 + se^2)      tau = EDGE_PRIOR_SD

  i.e. the posterior mean under a zero-mean prior: a +9 +/- 10.8pp estimate
  on 118 legs counts for ~1pp, not 5. Each leg is then priced as

      p_adj = p_market + believed / 100        ev = p_adj x price - 1

  and qualifies when ev >= a x MIN_EV, where ``a`` is the self-adjusting
  part: 1.0 until FEEDBACK_MIN ticket legs have settled, then
  clip(1 - GAIN x recent leg ROI, A_MIN, A_MAX) over the last WINDOW legs.
  Qualifying legs are ranked by ev, one per game, and added while combined
  odds <= MAX_COMBINED, legs < MAX_LEGS and every leg's freeze precedes the
  earliest tip (an acca must be placeable before its first game).
  >= 2 legs: 1u acca.  1 leg: no bet unless ``--allow-singles``.  0: no bet.
  A date's card is written once and then locked.

  Today this places no bet, which is the correct output: no cell's class
  edge is distinguishable from zero. The card shows, per cell, how much
  evidence exists and how many legs remain before a verdict.

History is recomputed from committed evidence on every run (no state file);
``--backfill`` is a walk-forward of this exact rule. Stdlib only; never
raises on empty or partial data.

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
from typing import Dict, List, Optional, Tuple

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from forecasting.clv import clv_shadow_fields  # noqa: E402
from scripts.clv_gate_report import _pick_line, card_grades  # noqa: E402

TICKET_DIR = "magolide"
#: One leg's outcome residual has SD ~ sqrt(p(1-p)) ~ 0.5; a class edge is
#: "decided" at one-sided 95% once n >= (1.645 * 50 / edge_pp)^2.
_VERDICT_Z = 1.645
_OUTCOME_SD_PP = 50.0
#: Fewer graded legs than this and a cell has no read at all.
_MIN_CELL_LEGS = 10


@dataclass(frozen=True)
class Rule:
    min_ev: float = 0.02
    # Prior SD, in points, of a cell's true class edge: how large a real edge
    # over the market we consider plausible before seeing the cell's results.
    edge_prior_sd: float = 4.0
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


@dataclass(frozen=True)
class CellStat:
    n: int
    class_edge_pp: float      # posterior mean: what the evidence supports
    raw_class_edge_pp: float
    raw_class_edge_se: float
    raw_slope: float          # diagnostic only: realised-on-claimed slope; not used to price

    @property
    def lower_bound_pp(self) -> float:
        return self.raw_class_edge_pp - _VERDICT_Z * self.raw_class_edge_se

    @property
    def legs_to_verdict(self) -> Optional[int]:
        """Legs still needed before a positive class edge of this size is decided."""
        if self.raw_class_edge_pp <= 0 or self.n == 0:
            return None
        return max(0, math.ceil((_VERDICT_Z * _OUTCOME_SD_PP / self.raw_class_edge_pp) ** 2) - self.n)


def cell_stats(prior_legs: List[dict], prior_sd: float) -> Dict[Tuple[str, str], CellStat]:
    """Per-(league, market) class edge from graded legs of earlier dates, shrunk by its own error."""
    groups: Dict[Tuple[str, str], List[dict]] = defaultdict(list)
    for leg in prior_legs:
        if leg["grade"] is not None:
            groups[(leg["league"], leg["market"])].append(leg)
    stats: Dict[Tuple[str, str], CellStat] = {}
    for key, legs in groups.items():
        n = len(legs)
        xs = [leg["edge"] for leg in legs]
        ys = [100.0 * (leg["grade"] - leg["p_market"]) for leg in legs]
        mean = sum(ys) / n
        # The residual's variance is the binary outcome's, so its error is
        # binomial: ~50/sqrt(n) points. The sample SD would call five identical
        # winners "+44 +/- 3" and believe them.
        p_bar = sum(leg["p_market"] for leg in legs) / n
        se = 100.0 * math.sqrt(max(p_bar * (1.0 - p_bar), 0.25 * 0.75) / n)
        mx = sum(xs) / n
        sxx = sum((x - mx) ** 2 for x in xs)
        slope = sum((x - mx) * (y - mean) for x, y in zip(xs, ys)) / sxx if n >= 3 and sxx > 1e-9 else 0.0
        believed = mean * prior_sd ** 2 / (prior_sd ** 2 + se ** 2) if n >= _MIN_CELL_LEGS else 0.0
        stats[key] = CellStat(n=n, class_edge_pp=believed, raw_class_edge_pp=mean,
                              raw_class_edge_se=se, raw_slope=slope)
    return stats


def adjusted_value(leg: dict, stat: Optional[CellStat]) -> Tuple[float, float]:
    """(p_adj, ev): the leg priced by its cell's measured claim calibration."""
    if stat is None:
        return leg["p_market"], leg["p_market"] * leg["price"] - 1.0
    p_adj = min(0.99, max(0.01, leg["p_market"] + stat.class_edge_pp / 100.0))
    return p_adj, p_adj * leg["price"] - 1.0


def load_pool(localdata: Path, grades: dict, *, probability: str, rule: Rule) -> Tuple[Dict[str, List[dict]], int]:
    """date -> eligible legs with card grades attached. Legs claiming more value
    than ``rule.max_claimed_ev`` are dropped (counted)."""
    pool: Dict[str, List[dict]] = defaultdict(list)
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
                    if price < rule.min_leg_odds or row.get("raw_probability") is None:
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
                    if fields["clv_p_market"] is None:
                        continue
                    market, selection = str(row.get("market") or ""), str(row.get("selection") or "")
                    pool[date].append({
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
                    })
    return {date: legs for date, legs in pool.items()}, implausible


def compose(legs: List[dict], stats: Dict[Tuple[str, str], CellStat], a: float, rule: Rule):
    """Pick the ticket under the rule. Returns (chosen, combined_odds, positive_value_legs)."""
    for leg in legs:
        leg["p_adj"], leg["ev"] = adjusted_value(leg, stats.get((leg["league"], leg["market"])))
    positive = [leg for leg in legs if leg["ev"] > 0.0]
    best_per_game: Dict[str, dict] = {}
    for leg in legs:
        if leg["ev"] < a * rule.min_ev:
            continue
        current = best_per_game.get(leg["game"])
        if current is None or leg["ev"] > current["ev"]:
            best_per_game[leg["game"]] = leg
    ranked = sorted(best_per_game.values(), key=lambda leg: -leg["ev"])
    chosen: List[dict] = []
    combined = 1.0
    for leg in ranked:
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
    return chosen, combined, positive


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
    """Compose every date in order; the cell statistics and the controller see
    only graded legs of earlier dates."""
    leg_profits: List[float] = []
    prior: List[dict] = []
    record: List[dict] = []
    for date in sorted(pool):
        stats = cell_stats(prior, rule.edge_prior_sd)
        a = controller_multiplier(leg_profits, rule)
        chosen, combined, positive = compose(pool[date], stats, a, rule)
        if len(chosen) == 1 and not rule.allow_singles:
            chosen, combined = [], 1.0
        profit = settle(chosen, combined)
        record.append({"date": date, "a": a, "legs": chosen, "combined": combined, "profit": profit,
                       "positive": len(positive), "pool": len(pool[date]), "stats": stats,
                       "threshold": a * rule.min_ev})
        if profit is not None:
            for leg in chosen:
                leg_profits.append(leg_profit(leg))
        prior.extend(leg for leg in pool[date] if leg["grade"] is not None)
    return record


def _leg_line(leg: dict) -> str:
    line = _pick_line(leg["line"], leg["market"], leg["selection"])
    shown = f" {line:+g}" if line is not None else ""
    return (f"  [{leg['league']}] {leg['home']} vs {leg['away']} · {leg['market'].upper()} full_game{shown}"
            f" -> {leg['selection'].upper()} · @{leg['price']:.3f} {leg['book']} · market {leg['p_market'] * 100:.1f}%"
            f" → adjusted {leg['p_adj'] * 100:.1f}% · expected value {leg['ev'] * 100:+.1f}%")


def render(record: List[dict], rule: Rule, *, probability: str, implausible: int = 0) -> str:
    today = record[-1]
    legs, combined = today["legs"], today["combined"]
    settled = [r for r in record if r["profit"] is not None]
    wins = sum(1 for r in settled if r["profit"] > 0)
    bank = 100.0 + sum(r["profit"] for r in settled)
    a = today["a"]
    out = [f"MA GOLIDE AUTO TICKET — {today['date']}", "=" * 72]
    if len(legs) >= 2:
        out.append(f"PAPER ACCA — {len(legs)} legs @ {combined:.3f} · stake 1.000u (paper)")
    elif len(legs) == 1:
        out.append(f"PAPER SINGLE — 1 leg @ {combined:.3f} · stake 1.000u (paper)")
    else:
        out.append(f"NO PAPER BET — 0 of {today['pool']} eligible leg(s) clear the expected-value bar of "
                   f"{today['threshold'] * 100:.1f}% after discounting each cell's claims by its measured hit rate.")
    if today["profit"] is not None:
        out.append(f"RESULT — {'WON' if today['profit'] > 0 else 'LOST'} {today['profit']:+.3f}u")
    out.append("")
    out.append("TICKET LEGS" if legs else "TICKET LEGS — none")
    for leg in legs:
        out.append(_leg_line(leg))
    out.append("")
    out.append("CELL EVIDENCE — what each cell's legs have really returned over the market, from graded legs of earlier dates only")
    out.append(f"  {'cell':<24}{'legs':>5} {'class edge':>16} {'believed':>9} {'lower bd':>9} {'claims real':>12} {'verdict':>18}")
    for key in sorted(today["stats"], key=lambda k: -today["stats"][k].n):
        s_ = today["stats"][key]
        se = f" ± {s_.raw_class_edge_se:.1f}" if s_.raw_class_edge_se == s_.raw_class_edge_se else ""
        todo = s_.legs_to_verdict
        verdict = "decided +" if s_.lower_bound_pp > 0 else (f"{todo} legs to go" if todo else "no positive edge")
        out.append(f"  {key[0] + ' / ' + key[1]:<24}{s_.n:>5} {s_.raw_class_edge_pp:>+7.1f}pp{se:<6}"
                   f" {s_.class_edge_pp:>+7.1f}pp {s_.lower_bound_pp:>+7.1f}pp {s_.raw_slope:>+11.2f}x {verdict:>18}")
    if not today["stats"]:
        out.append("  (no graded legs before this date)")
    out.append("")
    out.append(f"RULE · a bigger claim has not meant a better result, so the claimed edge prices nothing; each cell is "
               f"believed only for the class edge its legs have shown, shrunk by its own error (prior SD "
               f"{rule.edge_prior_sd:g}pp). Leg value = (market p + believed edge) × price − 1, claims from the "
               f"{probability} probability.")
    out.append(f"CONTROLLER · a = {a:.2f} on the {rule.min_ev * 100:.0f}% value bar · clip(1 − {rule.gain} × recent leg ROI, "
               f"{rule.a_min}, {rule.a_max}) · feedback active from {rule.feedback_min} settled ticket legs")
    settled_legs = sum(len(r["legs"]) for r in settled)
    out.append(f"RECORD · {len(settled)} ticket(s) settled: {wins} won / {len(settled) - wins} lost · "
               f"{settled_legs} legs · pending {len(record) - len(settled)} · paper bank {bank:.3f}u of 100u")
    out.append("")
    out.append(f"Pool today: {today['pool']} eligible leg(s) across leagues ({today['positive']} with any positive "
               f"discounted value). Ticket: max {rule.max_legs} legs, combined ≤ {rule.max_combined:.2f}, every leg "
               f"frozen before the earliest tip.")
    out.append(f"Excluded before the pool: leg odds < {rule.min_leg_odds:.2f}, or claimed value > "
               f"{rule.max_claimed_ev * 100:.0f}% (implausible edge, the per-league lane's own cap) — "
               f"{implausible} such leg(s) across all dates.")
    out.append("Paper only. No real-money stakes or automatic promotion.")
    return "\n".join(out) + "\n"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--localdata", default="localdata")
    parser.add_argument("--date", default=None, help="ticket date (default: latest frozen date)")
    parser.add_argument("--probability", choices=("calibrated", "raw"), default="calibrated")
    parser.add_argument("--min-ev", type=float, default=Rule.min_ev)
    parser.add_argument("--edge-prior-sd", type=float, default=Rule.edge_prior_sd)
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
    parser.add_argument("--backfill", action="store_true", help="print the walk-forward record for every date")
    parser.add_argument("--write", action="store_true", help="write localdata/magolide/auto_ticket_<date>.txt")
    parser.add_argument("--force", action="store_true", help="rewrite an already locked date (audit only)")
    args = parser.parse_args()
    rule = Rule(min_ev=args.min_ev, edge_prior_sd=args.edge_prior_sd, gain=args.gain, a_min=args.a_min, a_max=args.a_max,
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
        print(f"{'date':12s}{'a':>5s}{'pool':>6s}{'+value':>8s}{'legs':>5s}{'combined':>9s}  result")
        for r in record:
            result = "pending" if r["profit"] is None else f"{r['profit']:+.3f}u"
            print(f"{r['date']:12s}{r['a']:5.2f}{r['pool']:6d}{r['positive']:8d}{len(r['legs']):5d}{r['combined']:9.3f}  {result}")
        settled = [r for r in record if r["profit"] is not None]
        legs = [leg for r in settled for leg in r["legs"]]
        summary = f"\n{len(record)} dates · {len(settled)} ticket(s) settled ({sum(1 for r in settled if r['profit'] > 0)} won)"
        if legs:
            hit = sum(1 for leg in legs if leg["grade"] == 1.0) / len(legs)
            roi = sum(leg_profit(leg) for leg in legs) / len(legs)
            summary += f" · {len(legs)} legs · leg hit {hit * 100:.1f}% · leg ROI {roi * 100:+.1f}%"
        summary += f" · bank {100 + sum(r['profit'] for r in settled):.3f}u"
        print(summary + "\n")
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
