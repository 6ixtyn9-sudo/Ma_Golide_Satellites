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
  Four cards a day, each a different hypothesis with its own record, so the
  ledger can tell them apart:

    MODEL   the model's most confident calls (claimed edge), up to 5 legs;
    BANKER  the day's 3 strongest favourites (market 60%+): the cut that
            has lost least (favourite-longshot bias);
    EDGE    only legs clearing the bar above; no bet until a cell has
            proven an edge.

  MODEL and BANKER can place a ticket whenever qualifying timely legs exist;
  EDGE never bets without evidence, and the controller counts EDGE legs only,
  so the other cards' results cannot move the evidence bar. Each card:
  one leg per game, combined odds <= MAX_COMBINED, every leg frozen before
  the earliest tip; two or more legs: a 1u acca; one leg: a 1u single. A
  single is paper-only and still must pass the same price, claimed-value,
  market, and freeze filters. A date's card is re-composed as new freezes arrive.

  The four daily freezes are 10:00, 15:00, 23:00 and 00:00 UTC next day.
  The 15:00 freeze captures short-notice European/Asian lines after their
  decision cutoff but before tipoff; a 17:00 freeze was too late for a
  recurring 15:00-cutoff / 17:00-tip slate. A date can still have no ticket
  when it has no qualifying frozen leg.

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
import re
import sys
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from forecasting.clv import clv_shadow_fields, devig_two_way  # noqa: E402
from scripts.clv_gate_report import _pick_line, card_badges, card_closes, card_grades  # noqa: E402

TICKET_DIR = "magolide"
#: A cell is read as "proven" only at z >= 3 (one-sided, ~p 0.001). Twenty
#: cells are looked at every day, and the best of twenty noise reads sits
#: around z 1.9 on its own, so a 95 % bar would "prove" an edge to order.
_VERDICT_Z = 3.0
_OUTCOME_SD_PP = 50.0
#: Fewer graded legs than this and a cell has no read at all.
_MIN_CELL_LEGS = 10
#: The four freezes a day, by name and the ``Rule`` field holding their hour
#: (hours after 00:00 UTC of the slate date; 24 is 00:00 UTC next day). A card
#: places one acca per freeze, from the legs frozen by that hour and still to
#: tip after it, so the acca was genuinely placeable at that hour and never
#: changes after it.
FREEZES: Tuple[Tuple[str, str], ...] = (
    ("midday", "midday_freeze_hour"), ("afternoon", "afternoon_freeze_hour"),
    ("evening", "evening_freeze_hour"), ("late", "late_freeze_hour"))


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
    # Paper singles are allowed: a valid single is better than silently
    # skipping a slate with only one qualifying frozen opportunity.
    allow_singles: bool = True
    # The four freezes, in hours after 00:00 UTC of the slate date. Midday is
    # the Asian/Oceanian slate (it tips around 11:00-13:00 UTC); afternoon at
    # 15:00 captures a recurring 15:00-cutoff / 17:00-tip European slate;
    # evening is the first wave of the US
    # night slate (lines post two hours before a 00:00-01:00 UTC tip); late
    # is its second wave, the games tipping 02:00-04:00 UTC, frozen by 00:00
    # UTC next day (24). A game tipping between freezes, or frozen after the
    # last one, belongs to no acca.
    midday_freeze_hour: int = 10
    afternoon_freeze_hour: int = 15
    evening_freeze_hour: int = 23
    late_freeze_hour: int = 24

    def freeze_at(self, name: str, date: str) -> datetime:
        """The freeze's instant: its hour after 00:00 UTC on the slate date."""
        field = dict(FREEZES)[name]
        return datetime.fromisoformat(date).replace(tzinfo=timezone.utc) + timedelta(hours=getattr(self, field))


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


def _espn_moneyline_view(rows: List[dict]) -> Dict[str, Tuple[float, float]]:
    """"home"/"away" -> (ESPN's probability, the devigged market's), from ESPN's own full-game moneyline row.

    ESPN prices the moneyline while most of our picks are spreads and totals,
    so its view of a game is a second opinion on the side, not on the number.
    {} when the game has no ESPN moneyline row with a two-sided price.
    """
    best: Optional[Tuple[int, Dict[str, Tuple[float, float]]]] = None
    for row in rows:
        if row.get("model") != "provider:espn" or row.get("market") != "moneyline" or row.get("period") != "full_game":
            continue
        side_prices = (row.get("book") or {}).get("side_prices")
        p_raw = row.get("raw_probability")
        if not isinstance(side_prices, dict) or not isinstance(p_raw, (int, float)):
            continue
        p_market, _ = devig_two_way(side_prices.get("home"), side_prices.get("away"))
        if p_market is None:
            continue
        selection = str(row.get("selection") or "")
        p_home = float(p_raw) if selection == "home" else 1.0 - float(p_raw)
        # A game may carry both of ESPN's rows; the home one is the anchor.
        rank = 0 if selection == "home" else 1
        if best is None or rank < best[0]:
            best = (rank, {"home": (p_home, p_market), "away": (1.0 - p_home, 1.0 - p_market)})
    return best[1] if best else {}


def load_pool(
    localdata: Path, grades: dict, *, probability: str, rule: Rule, closes: Optional[dict] = None,
    badges: Optional[dict] = None,
) -> Tuple[Dict[str, List[dict]], int]:
    """date -> eligible legs with card grades (and closing quotes, when given) attached.

    Each leg also carries ``espn_pp``: how far ESPN's own moneyline view has
    our side above its market price, in points, when ESPN priced the game and
    the pick is on a side; None otherwise. Legs claiming more value than
    ``rule.max_claimed_ev`` are dropped (counted). With ``badges``, each leg
    carries its lane card's grade badge verbatim, for display only.
    """
    closes = closes or {}
    badges = badges or {}
    pool: Dict[str, List[dict]] = defaultdict(list)
    implausible = 0
    for path in sorted(glob.glob(str(localdata / "*" / "pick_lifecycle_state.json"))):
        league = Path(path).parent.name
        for date, games in (json.loads(Path(path).read_text()).get("frozen_by_date") or {}).items():
            for game_id, game in games.items():
                rows = game.get("rows") or []
                espn_view = _espn_moneyline_view(rows)
                for row in rows:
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
                    side = espn_view.get(selection)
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
                        "badge": badges.get(key),
                        "close": closes.get(key),
                        "espn_pp": (side[0] - side[1]) * 100.0 if side else None,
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


#: One card per hypothesis, each with its own record. The cards pick in this
#: order and no game appears on two tickets, so every card's rule reads "among
#: the games the cards before it left": proven edge first, then two models
#: agreeing, then one model's confidence, then the market's own favourites.
#: MODEL and BANKER may place a paper ticket whenever timely qualifying legs
#: exist; CONSENSUS when ESPN's view agrees with a pick; EDGE never without
#: evidence. None of them
#: is evidence of anything yet: a ticket's record needs tens of thousands of
#: tickets to detect a 2 % edge, so the ledgers are accountability, and the
#: search for an edge runs on picks (the cell reads and the closing line
#: below), not on tickets.
CARDS = (
    CardSpec("edge", "EDGE", "only legs whose league/market has proven an edge over the market; otherwise no bet"),
    CardSpec("consensus", "CONSENSUS", "our moneyline or spread pick where ESPN's own moneyline view also has our side as the value side, strongest agreement first"),
    CardSpec("model", "MODEL", "the model's most confident calls, one per game, up to 5 legs, combined odds ≤ 5.00"),
    CardSpec("banker", "BANKER", f"a market baseline, not a model: favourites at {BANKER_MIN_P:.0%}+ market chance, 3 per ticket, expected to lose the vig", max_legs=3),
)


def compose(legs: List[dict], stats: Dict[Tuple[str, str], CellStat], rule: Rule, spec: CardSpec, a: float = 1.0):
    """Pick one card's ticket: keep the eligible legs, rank them, best per game, add in
    order while the caps hold. Returns (chosen, combined_odds, positive_value_legs)."""
    for leg in legs:
        leg["p_adj"], leg["ev"] = adjusted_value(leg, stats.get((leg["league"], leg["market"])))
    positive = [leg for leg in legs if leg["ev"] > 0.0]
    if spec.key == "edge":
        threshold, rank, keep = a * rule.min_ev, (lambda leg: -leg["ev"]), (lambda leg: True)
    elif spec.key == "consensus":
        # No fitted bar: ESPN's probability for our side above the market's
        # price for it is agreement; the strongest agreements go on first.
        threshold, rank, keep = None, (lambda leg: -(leg.get("espn_pp") or 0.0)), (lambda leg: (leg.get("espn_pp") or 0.0) > 0.0)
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


def _utc(value: Any) -> Optional[datetime]:
    """An aware UTC datetime from an ISO string, or None."""
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        return None
    return parsed if parsed.tzinfo is not None else parsed.replace(tzinfo=timezone.utc)


def _frozen_before_and_tipping_after(leg: dict, at: datetime) -> bool:
    """Could this leg be in an acca placed at ``at``? Frozen by then, still to tip after."""
    cutoff, tip = _utc(leg.get("cutoff")), _utc(leg.get("tip"))
    return cutoff is not None and tip is not None and cutoff <= at and tip > at


def _number_word(n: int) -> str:
    return {2: "two", 3: "three", 4: "four"}.get(n, str(n))


def _freeze_label(hour: int) -> str:
    """A freeze hour after 00:00 UTC of the slate date as text, marking a next-day hour."""
    clock = f"{hour % 24:02d}:00"
    return f"{clock} UTC next day" if hour >= 24 else f"{clock} UTC"


def walk_forward(pool: Dict[str, List[dict]], rule: Rule) -> List[dict]:
    """Compose every card at every freeze for every date in order; the cell statistics
    and the controller see only graded legs of earlier dates.

    A freeze at hour H takes only legs frozen by H and still to tip after it,
    so each acca was placeable at H and is fixed from H on. Within a date no
    game is on two tickets: the cards pick in ``CARDS`` order at each freeze,
    from the games the earlier freezes left.
    """
    leg_profits: List[float] = []
    prior: List[dict] = []
    record: List[dict] = []
    for date in sorted(pool):
        stats = cell_stats(prior, rule.edge_prior_sd)
        a = controller_multiplier(leg_profits, rule)
        used_games: set = set()
        cards: Dict[str, dict] = {spec.key: {"tickets": []} for spec in CARDS}
        freezes: Dict[str, dict] = {}
        for freeze, _field in FREEZES:
            at = rule.freeze_at(freeze, date)
            open_at = [leg for leg in pool[date] if leg["game"] not in used_games and _frozen_before_and_tipping_after(leg, at)]
            freezes[freeze] = {"utc": _freeze_label(getattr(rule, _field)), "legs": len(open_at)}
            for spec in CARDS:
                chosen, combined, _ = compose(open_at, stats, rule, spec, a)
                if len(chosen) == 1 and not rule.allow_singles:
                    continue
                if not chosen:
                    continue
                cards[spec.key]["tickets"].append(
                    {"freeze": freeze, "legs": chosen, "combined": combined, "profit": settle(chosen, combined)}
                )
                used_games.update(leg["game"] for leg in chosen)
                open_at = [leg for leg in open_at if leg["game"] not in used_games]
        for ticket in cards["edge"]["tickets"]:
            if ticket["profit"] is not None:
                leg_profits.extend(leg_profit(leg) for leg in ticket["legs"])
        for leg in pool[date]:
            leg.setdefault("ev", leg["p_market"] * leg["price"] - 1.0)
        positive = sum(1 for leg in pool[date] if leg["ev"] > 0.0)
        record.append({"date": date, "a": a, "cards": cards, "freezes": freezes, "positive": positive,
                       "pool": len(pool[date]), "stats": stats, "threshold": a * rule.min_ev})
        prior.extend(leg for leg in pool[date] if leg["grade"] is not None)
    return record


#: The lane card's badge for a pick it has not settled yet (forecasting.operator._grade_badge).
PENDING_BADGE = "⏳ PENDING"


def _grade_badge(leg: dict) -> str:
    """The leg's grade exactly as its lane card shows it; pending until the lane settles it.

    The badge is read back from the lane card itself, so the two cards cannot
    disagree; the float grade is the fallback for a leg built without one.
    """
    return leg.get("badge") or {1.0: "✅ WIN", 0.0: "❌ LOSS"}.get(leg["grade"], PENDING_BADGE)


def _leg_line(leg: dict, width: int) -> str:
    line = _pick_line(leg["line"], leg["market"], leg["selection"])
    pick = leg["market"].upper() + (f" {line:+g}" if line is not None else "") + f" {leg['selection'].upper()}"
    return (f"  {leg['league']:<8}{leg['home'] + ' vs ' + leg['away']:<{width}}  {pick:<20}"
            f"@{leg['price']:.3f}  {leg['book']}  · {_grade_badge(leg)}")


#: The result word a ticket line prints -> the mark that goes before it.
_RESULT_MARKS = {"WON": "✅", "LOST": "❌", "pending": "⏳"}
_MARKED_RESULT = re.compile(r"RESULT (✅|❌|⏳) ")
_MARKED_LEG = re.compile(r"\s{2}· (✅ WIN|❌ LOSS|➖ PUSH|⚪ VOID|⏳ PENDING)$")
#: The matchup-and-pick tail of a rendered leg line, once the lane field is taken off the front.
_MATCHUP_PICK = re.compile(
    r"^(?P<home>.+?) vs (?P<away>.+?)\s{2,}(?P<market>MONEYLINE|SPREAD|TOTAL)(?: (?P<line>[+-]?\d+(?:\.\d+)?))?"
    r" (?P<sel>HOME|AWAY|OVER|UNDER)\s+@\d+\.\d{3}\s{2}(?P<book>.+)$"
)


def remark_existing(localdata: Path, badges: dict) -> List[str]:
    """Append the grade marks to every dated card under ``localdata/magolide``, in place and idempotently.

    Older cards were composed before the marks existed and are never re-composed (a placed acca
    never changes), so each leg takes its lane card's badge and each ticket the mark for the result
    it already prints. Nothing else on a card changes: a leg with no badge on any lane card is left
    as it is. Returns the cards that changed.
    """
    lanes = sorted((p.name for p in localdata.iterdir() if p.is_dir() and p.name != TICKET_DIR),
                   key=len, reverse=True)  # longest first: "nba_g_league" before "nba"
    changed = []
    for path in sorted((localdata / TICKET_DIR).glob("auto_ticket_*.txt")):
        out, touched = [], False
        for text in path.read_text(encoding="utf-8").splitlines():
            line = text
            if "RESULT " in line and not _MARKED_RESULT.search(line):
                line = re.sub(r"RESULT (WON|LOST|pending)\b",
                              lambda m: f"RESULT {_RESULT_MARKS[m.group(1)]} {m.group(1)}", line, count=1)
            elif text.startswith("  ") and " vs " in text and "@" in text and not _MARKED_LEG.search(text):
                body = text[2:]
                lane = next((name for name in lanes if body.startswith(name)), None)
                found = _MATCHUP_PICK.match(body[len(lane):].lstrip()) if lane else None
                if found:
                    market, sel = found["market"].lower(), found["sel"].lower()
                    # The card prints the line pick-referenced already, which is the key's convention too.
                    key = (lane, found["home"].strip(), found["away"].strip(), market, sel,
                           float(found["line"]) if found["line"] else None)
                    badge = badges.get(key)
                    if badge:
                        line = f"{text}  · {badge}"
            touched = touched or line != text
            out.append(line)
        if touched:
            path.write_text("\n".join(out) + "\n", encoding="utf-8")
            changed.append(path.name)
    return changed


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
    tickets = today["cards"][spec.key]["tickets"]
    every = [ticket for r in record for ticket in r["cards"][spec.key]["tickets"]]
    settled = [ticket for ticket in every if ticket["profit"] is not None]
    wins = sum(1 for ticket in settled if ticket["profit"] > 0)
    out = [f"{spec.title} · {spec.rule}"]
    shown = [leg for ticket in tickets for leg in ticket["legs"]]
    width = max((len(f"{leg['home']} vs {leg['away']}") for leg in shown), default=0)
    for freeze, _field in FREEZES:
        ticket = next((t for t in tickets if t["freeze"] == freeze), None)
        at = today["freezes"][freeze]
        if ticket is None:
            if at["legs"] == 0:
                why = f"nothing frozen by {at['utc']} was still to tip"
            elif spec.key == "banker":
                why = f"no favourite at {BANKER_MIN_P:.0%}+ left"
            elif spec.key == "edge":
                why = "nothing proven yet"
            elif spec.key == "consensus":
                why = "no pick with ESPN's view on our side left"
            else:
                why = "no qualifying eligible pick left"
            out.append(f"  {freeze} · no bet — {why}")
            continue
        legs, profit = ticket["legs"], ticket["profit"]
        result = "pending" if profit is None else f"{'WON' if profit > 0 else 'LOST'} {profit:+.3f}u"
        # The lane cards' mark on the ticket itself: ✅ won, ❌ lost, ⏳ still open.
        mark = "⏳" if profit is None else ("✅" if profit > 0 else "❌")
        count = f"{len(legs)} leg{'s' if len(legs) > 1 else ''}"
        out.append(f"  {freeze} · {count} @ {ticket['combined']:.3f} · 1.000u · RESULT {mark} {result}")
        out.extend(_leg_line(leg, width) for leg in legs)
    days = f"{len(record)} day{'s' if len(record) != 1 else ''}"
    if every:
        rec = (f"  RECORD  {days} · {len(every)} ticket{'s' if len(every) != 1 else ''} · {wins} won, "
               f"{len(settled) - wins} lost, {len(every) - len(settled)} open · bank "
               f"{100 + sum(ticket['profit'] for ticket in settled):.3f}u")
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


def lanes_short_of_history(localdata: Path) -> List[str]:
    """Lanes whose own ``history_status.json`` says they are below the first-forecast floor.

    Each lane writes that file when it publishes its picks: reconciled finals on
    file against the model's floor. A lane with no file (never published, or
    retired before the field existed) is not listed.
    """
    out: List[str] = []
    for path in sorted(localdata.glob("*/history_status.json")):
        try:
            status = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        have, floor = int(status.get("reconciled_finals", 0)), int(status.get("first_forecast_floor", 0))
        if 0 < floor and have < floor:
            out.append(f"{path.parent.name} {have}/{floor}")
    return out


def render(
    record: List[dict], rule: Rule, pool: Optional[Dict[str, List[dict]]] = None, waiting: Optional[List[str]] = None
) -> str:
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
    clocks = [today["freezes"][freeze]["utc"] for freeze, _field in FREEZES]
    out.append(f"RULES    {_number_word(len(FREEZES))} freezes a day, {', '.join(clocks[:-1])} and {clocks[-1]}: "
               f"each card places at most one paper ticket per freeze from legs frozen by then and still to tip; "
               f"singles allowed, one game per ticket, cards picking in order {' → '.join(spec.title for spec in CARDS)} · "
               f"this file is re-composed at every tick; a placed ticket never changes, its result does")
    if waiting:
        out.append("HISTORY  lanes still short of a first forecast (reconciled finals on file / floor): " + " · ".join(waiting))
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
    parser.add_argument("--allow-singles", action=argparse.BooleanOptionalAction, default=Rule.allow_singles,
                        help="allow paper singles when only one qualifying leg is available (default: enabled)")
    parser.add_argument("--midday-freeze-hour", type=int, default=Rule.midday_freeze_hour,
                        help="hours after 00:00 UTC of the slate date (default 10)")
    parser.add_argument("--afternoon-freeze-hour", type=int, default=Rule.afternoon_freeze_hour,
                        help="hours after 00:00 UTC of the slate date (default 17)")
    parser.add_argument("--evening-freeze-hour", type=int, default=Rule.evening_freeze_hour,
                        help="hours after 00:00 UTC of the slate date (default 23)")
    parser.add_argument("--late-freeze-hour", type=int, default=Rule.late_freeze_hour,
                        help="hours after 00:00 UTC of the slate date (default 24 = 00:00 UTC next day)")
    parser.add_argument("--backfill", action="store_true", help="print the walk-forward record for every date")
    parser.add_argument("--write", action="store_true", help="write localdata/magolide/auto_ticket_<date>.txt")
    parser.add_argument("--remark-existing", action="store_true",
                        help="with --write: append the grade marks to the older dated cards in place")
    args = parser.parse_args()
    rule = Rule(min_ev=args.min_ev, edge_prior_sd=args.edge_prior_sd, gain=args.gain, a_min=args.a_min, a_max=args.a_max,
                window=args.window, feedback_min=args.feedback_min, max_legs=args.max_legs,
                max_combined=args.max_combined, min_leg_odds=args.min_leg_odds, max_claimed_ev=args.max_claimed_ev,
                allow_singles=args.allow_singles, midday_freeze_hour=args.midday_freeze_hour,
                afternoon_freeze_hour=args.afternoon_freeze_hour, evening_freeze_hour=args.evening_freeze_hour,
                late_freeze_hour=args.late_freeze_hour)
    localdata = Path(args.localdata)
    if args.remark_existing:
        if not args.write or os.environ.get("ALLOW_MAGOLIDE_WRITES") != "true":
            sys.exit("refusing to write: --remark-existing needs --write and ALLOW_MAGOLIDE_WRITES=true")
        changed = remark_existing(localdata, card_badges(localdata))
        print(f"remarked {len(changed)} card(s): {', '.join(changed)}" if changed else "no card needed a mark")
        return
    pool, _ = load_pool(localdata, card_grades(localdata), probability=args.probability, rule=rule,
                        closes=card_closes(localdata), badges=card_badges(localdata))
    if not pool:
        print("no eligible frozen legs found")
        return
    record = walk_forward(pool, rule)
    if args.backfill:
        print(f"{'date':12s}{'card':10s}{'freeze':8s}{'pool':>6s}{'legs':>5s}{'combined':>9s}  result")
        for r in record:
            for spec in CARDS:
                tickets = r["cards"][spec.key]["tickets"]
                if not tickets:
                    print(f"{r['date']:12s}{spec.key:10s}{'-':8s}{r['pool']:6d}{0:5d}{1.0:9.3f}  no bet")
                for t in tickets:
                    result = "pending" if t["profit"] is None else f"{t['profit']:+.3f}u"
                    print(f"{r['date']:12s}{spec.key:10s}{t['freeze']:8s}{r['pool']:6d}{len(t['legs']):5d}{t['combined']:9.3f}  {result}")
        print()
        for spec in CARDS:
            settled = [t for r in record for t in r["cards"][spec.key]["tickets"] if t["profit"] is not None]
            legs = [leg for t in settled for leg in t["legs"]]
            summary = (f"{spec.key:<9} {len(record)} days · {len(settled)} ticket(s) settled "
                       f"({sum(1 for t in settled if t['profit'] > 0)} won)")
            if legs:
                hit = sum(1 for leg in legs if leg["grade"] == 1.0) / len(legs)
                roi = sum(leg_profit(leg) for leg in legs) / len(legs)
                summary += f" · {len(legs)} legs · leg hit {hit * 100:.1f}% · leg ROI {roi * 100:+.1f}%"
            summary += f" · bank {100 + sum(t['profit'] for t in settled):.3f}u"
            print(summary)
        print()
    if args.date is not None:
        record = [r for r in record if r["date"] <= args.date]  # the record as of that date
        if not record:
            print(f"no eligible frozen legs on {args.date}")
            return
    card = render(record, rule, pool, waiting=lanes_short_of_history(localdata))
    print(card)
    if args.write:
        if os.environ.get("ALLOW_MAGOLIDE_WRITES") != "true":
            sys.exit("refusing to write: set ALLOW_MAGOLIDE_WRITES=true")
        # No lock: the day's file is re-composed at every tick from the legs
        # frozen so far. Honesty is the compose rule -- every ticket drawn only
        # from legs frozen before its first tip -- not the file's timestamp.
        target = localdata / TICKET_DIR / f"auto_ticket_{record[-1]['date']}.txt"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(card, encoding="utf-8")
        print(f"wrote {target}")


if __name__ == "__main__":
    main()
