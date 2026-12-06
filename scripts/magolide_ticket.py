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
  Three cards a day, each a different hypothesis with its own record, so the
  ledger can tell them apart:

    MODEL   the model's most confident calls (claimed edge), up to 5 legs;
    BANKER  the day's 3 strongest favourites (market 60%+): the cut that
            has lost least (favourite-longshot bias);
    EDGE    only legs clearing the bar above; no bet until a cell has
            proven an edge.

  The product places a ticket every day through MODEL and BANKER; EDGE
  never bets without evidence, and the controller counts EDGE legs only,
  so the other cards' results cannot move the evidence bar. Each card:
  one leg per game, combined odds <= MAX_COMBINED, every leg frozen before
  the earliest tip; two or more legs: a 1u acca; one leg: no ticket unless
  ``--allow-singles``. A date's card file is written once and then locked.

  Today no cell's class edge is distinguishable from zero, so EDGE is
  silent. The file states each card's ticket and record, and the three
  cells closest to a proven edge with how many legs each still needs.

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

from forecasting.clv import clv_shadow_fields, devig_two_way  # noqa: E402
from scripts.clv_gate_report import _pick_line, card_closes, card_grades  # noqa: E402

TICKET_DIR = "magolide"
#: A cell is read as "proven" only at z >= 3 (one-sided, ~p 0.001). Twenty
#: cells are looked at every day, and the best of twenty noise reads sits
#: around z 1.9 on its own, so a 95 % bar would "prove" an edge to order.
_VERDICT_Z = 3.0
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
    # 200 EDGE legs: at 50 the window's own ROI noise (±13 pp) moved the bar
    # ±35 % on nothing; at 200 it is ±6.5 pp.
    window: int = 200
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
    games: int                # distinct games the n legs sit in; the error unit
    class_edge_pp: float      # posterior mean: what the evidence supports
    raw_class_edge_pp: float
    raw_class_edge_se: float
    raw_slope: float          # diagnostic only: realised-on-claimed slope; not used to price
    market_p: float           # mean devigged market probability of the cell's legs

    @property
    def lower_bound_pp(self) -> float:
        return self.raw_class_edge_pp - _VERDICT_Z * self.raw_class_edge_se

    @property
    def games_to_verdict(self) -> Optional[int]:
        """Games still needed before a positive class edge of this size is decided.

        Legs in one game share a result, so games, not legs, buy precision: the
        per-game error is ``se × √games``, and the cell needs ``(z × that / edge)²``
        games in all.
        """
        if self.raw_class_edge_pp <= 0 or self.games < 2:
            return None
        sd_game = self.raw_class_edge_se * math.sqrt(self.games)
        need_games = (_VERDICT_Z * sd_game / self.raw_class_edge_pp) ** 2
        return max(0, math.ceil(need_games - 1e-9) - self.games)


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
        # Legs of one game share a result (2.6 per game on average), so the
        # error is binomial on the game count, not the leg count: counted by
        # leg it is x1.36 too narrow on the pooled sample. The sample SD
        # would call five identical winners "+44 +/- 3" and believe them.
        p_bar = sum(leg["p_market"] for leg in legs) / n
        games = len({leg["game"] for leg in legs})
        se = 100.0 * math.sqrt(max(p_bar * (1.0 - p_bar), 0.25 * 0.75) / games)
        mx = sum(xs) / n
        sxx = sum((x - mx) ** 2 for x in xs)
        slope = sum((x - mx) * (y - mean) for x, y in zip(xs, ys)) / sxx if n >= 3 and sxx > 1e-9 else 0.0
        believed = mean * prior_sd ** 2 / (prior_sd ** 2 + se ** 2) if n >= _MIN_CELL_LEGS else 0.0
        stats[key] = CellStat(n=n, games=games, class_edge_pp=believed, raw_class_edge_pp=mean,
                              raw_class_edge_se=se, raw_slope=slope, market_p=p_bar)
    return stats


def adjusted_value(leg: dict, stat: Optional[CellStat]) -> Tuple[float, float]:
    """(p_adj, ev): the leg priced by its cell's measured claim calibration."""
    if stat is None:
        return leg["p_market"], leg["p_market"] * leg["price"] - 1.0
    p_adj = min(0.99, max(0.01, leg["p_market"] + stat.class_edge_pp / 100.0))
    return p_adj, p_adj * leg["price"] - 1.0


def load_pool(
    localdata: Path, grades: dict, *, probability: str, rule: Rule, closes: Optional[dict] = None
) -> Tuple[Dict[str, List[dict]], int]:
    """date -> eligible legs with card grades (and closing quotes, when given) attached.

    Legs claiming more value than ``rule.max_claimed_ev`` are dropped (counted).
    """
    closes = closes or {}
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
                    key = (league, row.get("home"), row.get("away"), market, selection,
                           _pick_line(row.get("line"), market, selection))
                    pool[date].append({
                        "league": league, "date": date, "game": game_id,
                        "home": row.get("home"), "away": row.get("away"),
                        "market": market, "selection": selection, "line": row.get("line"),
                        "price": float(price), "book": book.get("book") or book.get("provider"),
                        "p": p, "p_market": fields["clv_p_market"], "edge": (p - fields["clv_p_market"]) * 100.0,
                        "n": int((row.get("calibration") or {}).get("n") or 0),
                        "cutoff": str(game.get("decision_cutoff_utc") or ""),
                        "tip": str(game.get("scheduled_utc") or ""),
                        "grade": grades.get(key),
                        "close": closes.get(key),
                    })
    return {date: legs for date, legs in pool.items()}, implausible


#: A "banker" is a favourite the market prices at this or more.
BANKER_MIN_P = 0.60


@dataclass(frozen=True)
class CardSpec:
    key: str
    title: str
    rule: str  # the one line the card prints under its title
    max_legs: Optional[int] = None  # None: the rule's cap


#: One card per hypothesis, each with its own record. MODEL and BANKER place a
#: ticket every day; EDGE never bets without evidence. None of the three is
#: evidence of anything yet: a ticket's record needs tens of thousands of
#: tickets to detect a 2 % edge, so the ledgers are accountability, and the
#: search for an edge runs on picks (the cell reads below) and on closing
#: prices, not on tickets.
CARDS = (
    CardSpec("model", "MODEL", "the model's most confident calls, one per game, up to 5 legs, combined odds ≤ 5.00"),
    CardSpec("banker", "BANKER", f"a market baseline, not a model: the day's 3 favourites at {BANKER_MIN_P:.0%}+ market chance, expected to lose the vig", max_legs=3),
    CardSpec("edge", "EDGE", "only legs whose league/market has proven an edge over the market; otherwise no bet"),
)


def compose(legs: List[dict], stats: Dict[Tuple[str, str], CellStat], rule: Rule, spec: CardSpec, a: float = 1.0):
    """Pick one card's ticket: keep the eligible legs, rank them, best per game, add in
    order while the caps hold. Returns (chosen, combined_odds, positive_value_legs)."""
    for leg in legs:
        leg["p_adj"], leg["ev"] = adjusted_value(leg, stats.get((leg["league"], leg["market"])))
    positive = [leg for leg in legs if leg["ev"] > 0.0]
    if spec.key == "edge":
        threshold, rank, keep = a * rule.min_ev, (lambda leg: -leg["ev"]), (lambda leg: True)
    elif spec.key == "model":
        threshold, rank, keep = None, (lambda leg: -leg["edge"]), (lambda leg: True)
    else:
        threshold, rank, keep = None, (lambda leg: -leg["p_market"]), (lambda leg: leg["p_market"] >= BANKER_MIN_P)
    best_per_game: Dict[str, dict] = {}
    for leg in legs:
        if not keep(leg) or (threshold is not None and leg["ev"] < threshold):
            continue
        current = best_per_game.get(leg["game"])
        if current is None or rank(leg) < rank(current):
            best_per_game[leg["game"]] = leg
    ranked = sorted(best_per_game.values(), key=rank)
    chosen: List[dict] = []
    combined = 1.0
    for leg in ranked:
        if len(chosen) >= (spec.max_legs or rule.max_legs):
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
    """Compose every card for every date in order; the cell statistics and the
    controller see only graded legs of earlier dates."""
    leg_profits: List[float] = []
    prior: List[dict] = []
    record: List[dict] = []
    for date in sorted(pool):
        stats = cell_stats(prior, rule.edge_prior_sd)
        a = controller_multiplier(leg_profits, rule)
        cards: Dict[str, dict] = {}
        for spec in CARDS:
            chosen, combined, positive = compose(pool[date], stats, rule, spec, a)
            if len(chosen) == 1 and not rule.allow_singles:
                chosen, combined = [], 1.0
            cards[spec.key] = {"legs": chosen, "combined": combined, "profit": settle(chosen, combined)}
        if cards["edge"]["profit"] is not None:
            leg_profits.extend(leg_profit(leg) for leg in cards["edge"]["legs"])
        record.append({"date": date, "a": a, "cards": cards, "positive": len(positive), "pool": len(pool[date]),
                       "stats": stats, "threshold": a * rule.min_ev})
        prior.extend(leg for leg in pool[date] if leg["grade"] is not None)
    return record


def _leg_line(leg: dict, width: int) -> str:
    line = _pick_line(leg["line"], leg["market"], leg["selection"])
    pick = leg["market"].upper() + (f" {line:+g}" if line is not None else "") + f" {leg['selection'].upper()}"
    return f"  {leg['league']:<8}{leg['home'] + ' vs ' + leg['away']:<{width}}  {pick:<20}@{leg['price']:.3f}  {leg['book']}"


def _closest_lines(stats: Dict[Tuple[str, str], CellStat], limit: int = 3) -> List[str]:
    """The cells nearest to a proven edge. Everything else is noise until it gets there."""
    ahead = [(key, s) for key, s in stats.items() if s.n >= _MIN_CELL_LEGS and s.raw_class_edge_pp > 0]
    ahead.sort(key=lambda ks: ks[1].games_to_verdict or 0)
    if not ahead:
        return [f"  none yet: no league/market with {_MIN_CELL_LEGS}+ settled legs is beating the market"]
    lines = []
    for key, s in ahead[:limit]:
        todo = s.games_to_verdict
        verdict = "proven" if todo == 0 else f"~{todo:,} games to go"
        market = 100.0 * s.market_p
        lines.append(f"  {' / '.join(key):<22}{s.games:>4} games  hit {market + s.raw_class_edge_pp:.1f}% vs market "
                     f"{market:.1f}% ±{s.raw_class_edge_se:.1f}   {verdict}")
    return lines


def _card_block(record: List[dict], rule: Rule, spec: CardSpec) -> List[str]:
    today = record[-1]
    legs, combined = today["cards"][spec.key]["legs"], today["cards"][spec.key]["combined"]
    settled = [r for r in record if r["cards"][spec.key]["profit"] is not None]
    bets = [r for r in record if r["cards"][spec.key]["legs"]]
    wins = sum(1 for r in settled if r["cards"][spec.key]["profit"] > 0)
    out = [f"{spec.title} · {spec.rule}"]
    if legs:
        profit = today["cards"][spec.key]["profit"]
        result = "pending" if profit is None else f"{'WON' if profit > 0 else 'LOST'} {profit:+.3f}u"
        out.append(f"  {len(legs)} leg{'s' if len(legs) > 1 else ''} @ {combined:.3f} · 1.000u · RESULT {result}")
        width = max(len(f"{leg['home']} vs {leg['away']}") for leg in legs)
        out.extend(_leg_line(leg, width) for leg in legs)
    else:
        if spec.key == "banker":
            why = f"fewer than 2 favourites at {BANKER_MIN_P:.0%}+ today"
        elif spec.key == "edge":
            why = "nothing proven yet"
        else:
            why = "fewer than 2 eligible legs today"
        out.append(f"  no bet — {why}")
    days = f"{len(record)} day{'s' if len(record) != 1 else ''}"
    if bets:
        rec = (f"  RECORD  {days} · {len(bets)} ticket{'s' if len(bets) != 1 else ''} · {wins} won, "
               f"{len(settled) - wins} lost, {len(bets) - len(settled)} open · bank {100 + sum(r['cards'][spec.key]['profit'] for r in settled):.3f}u")
    else:
        rec = f"  RECORD  {days} · no tickets · bank 100.000u"
    out.append(rec)
    return out


def _close_moved_toward_us(leg: dict, close_line: float) -> Optional[bool]:
    """Direction of a line move in the pick's favour, pick-referenced.

    More points to a picked side, or a higher number for OVER and a lower one
    for UNDER, is the market coming to us. None when the direction is unknown.
    """
    ours = _pick_line(leg.get("line"), leg["market"], leg["selection"])
    if ours is None:
        return None
    if leg["selection"] == "under":
        return close_line < ours
    return close_line > ours


def _closing_lines(pool: Dict[str, List[dict]]) -> List[str]:
    """Did the frozen price beat the close? The pick-level read, over every settled leg.

    Where the close sits on the pick's own line the two devigged prices compare
    directly (positive = the market came to the pick). Where the line moved, the
    move's direction is the fact. Both are counted over the whole pool, by game.
    """
    priced: List[dict] = []
    toward = against = 0
    settled = 0
    for legs in pool.values():
        for leg in legs:
            if leg["grade"] is None:
                continue
            settled += 1
            close = leg.get("close")
            if not close:
                continue
            if close.get("same_line") and close.get("opposite_price"):
                p_close, _ = devig_two_way(close.get("price"), close.get("opposite_price"))
                if p_close is not None:
                    leg["clv_close_pp"] = (leg["p_market"] - p_close) * 100.0
                    priced.append(leg)
            elif close.get("line") is not None:
                moved = _close_moved_toward_us(leg, float(close["line"]))
                if moved is True:
                    toward += 1
                elif moved is False:
                    against += 1
    if not priced and not (toward or against):
        return ["CLOSING LINE  no closing prices captured yet"] if settled else []
    out = []
    if priced:
        per_game: Dict[str, List[float]] = defaultdict(list)
        for leg in priced:
            per_game[leg["game"]].append(leg["clv_close_pp"])
        game_means = [sum(v) / len(v) for v in per_game.values()]
        mean = sum(game_means) / len(game_means)
        se = (math.sqrt(sum((x - mean) ** 2 for x in game_means) / (len(game_means) - 1) / len(game_means))
              if len(game_means) > 1 else float("nan"))
        beat = sum(1 for leg in priced if leg["clv_close_pp"] > 0)
        out.append(f"CLOSING LINE  {len(priced)} settled legs with a close on our line · frozen price vs close "
                   f"{mean:+.1f} ±{se:.1f} · beat it on {beat} of {len(priced)}")
    else:
        out.append("CLOSING LINE  no settled leg with a close on our line yet")
    if toward or against:
        out.append(f"              line moved toward us on {toward} leg{'s' if toward != 1 else ''}, "
                   f"against us on {against}")
    return out


def _measured_prior_sd(stats: Dict[Tuple[str, str], CellStat]) -> Optional[float]:
    """""What the cells themselves say τ is: between-cell SD net of sampling noise.

    Method of moments: var(raw edges) − mean(se²), floored at zero. Zero means
    the cells are indistinguishable from one another at the current n, so the
    τ the rule uses is a stated prior and not a measurement.
    """
    cells = [s for s in stats.values() if s.n >= _MIN_CELL_LEGS]
    if len(cells) < 3:
        return None
    edges = [s.raw_class_edge_pp for s in cells]
    mean = sum(edges) / len(edges)
    between = sum((e - mean) ** 2 for e in edges) / (len(edges) - 1)
    noise = sum(s.raw_class_edge_se ** 2 for s in cells) / len(cells)
    return math.sqrt(max(0.0, between - noise))


def render(record: List[dict], rule: Rule, pool: Optional[Dict[str, List[dict]]] = None) -> str:
    today = record[-1]
    title = f"MA GOLIDE AUTO TICKETS · {today['date']}"
    out = [title, "=" * len(title), ""]
    for spec in CARDS:
        out.extend(_card_block(record, rule, spec))
        out.append("")
    if today["stats"]:
        out.append("CLOSEST TO PROVING AN EDGE")
        out.extend(_closest_lines(today["stats"]))
        out.append("")
    closing = _closing_lines(pool) if pool else []
    if closing:
        out.extend(closing)
        out.append("")
    prior = _measured_prior_sd(today["stats"])
    prior_text = f"τ {rule.edge_prior_sd:.1f} pts is a stated prior (cells so far say ≈{prior:.1f})" if prior is not None else f"τ {rule.edge_prior_sd:.1f} pts is a stated prior"
    out.append(f"TODAY    {today['pool']} eligible leg(s): odds ≥ {rule.min_leg_odds:.2f}, claimed value ≤ "
               f"{rule.max_claimed_ev * 100:.0f}% · edge bar {today['threshold'] * 100:.1f}% (a = {today['a']:.2f}) · {prior_text}")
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
    pool, _ = load_pool(localdata, card_grades(localdata), probability=args.probability, rule=rule,
                        closes=card_closes(localdata))
    if not pool:
        print("no eligible frozen legs found")
        return
    record = walk_forward(pool, rule)
    if args.backfill:
        print(f"{'date':12s}{'card':7s}{'pool':>6s}{'legs':>5s}{'combined':>9s}  result")
        for r in record:
            for spec in CARDS:
                c = r["cards"][spec.key]
                result = "no bet" if not c["legs"] else ("pending" if c["profit"] is None else f"{c['profit']:+.3f}u")
                print(f"{r['date']:12s}{spec.key:7s}{r['pool']:6d}{len(c['legs']):5d}{c['combined']:9.3f}  {result}")
        print()
        for spec in CARDS:
            settled = [r for r in record if r["cards"][spec.key]["profit"] is not None]
            legs = [leg for r in settled for leg in r["cards"][spec.key]["legs"]]
            summary = (f"{spec.key:<6} {len(record)} days · {len(settled)} ticket(s) settled "
                       f"({sum(1 for r in settled if r['cards'][spec.key]['profit'] > 0)} won)")
            if legs:
                hit = sum(1 for leg in legs if leg["grade"] == 1.0) / len(legs)
                roi = sum(leg_profit(leg) for leg in legs) / len(legs)
                summary += f" · {len(legs)} legs · leg hit {hit * 100:.1f}% · leg ROI {roi * 100:+.1f}%"
            summary += f" · bank {100 + sum(r['cards'][spec.key]['profit'] for r in settled):.3f}u"
            print(summary)
        print()
    if args.date is not None:
        record = [r for r in record if r["date"] <= args.date]  # the record as of that date
        if not record:
            print(f"no eligible frozen legs on {args.date}")
            return
    card = render(record, rule, pool)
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
