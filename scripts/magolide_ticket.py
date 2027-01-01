"""Magolide Auto Ticket: one daily cross-league paper ticket from the eligible legs.

Pool
  Every frozen full-game pick row of the date whose league lane marked it
  ``ELIGIBLE_CLEAN`` (model, price and calibration gates passed, no blockers)
  with a two-sided named-book price at or above ``--min-leg-odds`` and a
  claimed value (``p x price - 1``) within the lane's own ``--max-claimed-ev``
  plausibility cap. The per-league ROI-band gate is not applied.

Selection (dynamic: learned from outcomes, walk-forward, nothing hard-coded)
  A model's *claimed* edge over the market is not evidence until it has come
  true, and in the eligible pool it carries no reliable information: on the
  full Dec/Jan graded pool (~4,500 legs) the realised residual regresses on
  the claimed edge with a league-split slope -- NCAA_M -0.56 +/- 0.38 (inside
  its cells bigger claims did worse; MODEL-style picks -17.3%, INVERTED-style
  +2.7%) against +0.29 +/- 0.33 pooled over the other leagues (MODEL-style
  +15.4% but not significant). The global INVERTED card's +26.9% against
  MODEL's -12.3% is therefore an NCAA_M phenomenon, not a licence to flip
  the ranking everywhere (issue #332). The card prints each league's slope
  from its own prior legs (``claimed_edge_slopes``); no selection reads it
  until a league's slope interval excludes 0 at n >= 200. So the claimed
  edge is NOT used to pick legs for EDGE. What is estimable is each cell's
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
  Four cards, each a different hypothesis with its own record, so the
  ledger can tell them apart:

    EDGE      only legs clearing the bar above; no bet until a cell has
              proven an edge;
    MODEL     the model's most confident calls (claimed edge), up to 5 legs;
    BANKER    the day's 3 strongest favourites (market 60%+): the cut that
              has lost least (favourite-longshot bias);
    INVERTED  MODEL's mirror: its least confident calls (the most negative
              claimed edge), the parallel ledger for the finding that the
              claimed edge carries no reliable information -- and in NCAA_M
              ranks backwards. It picks last, from the games the other cards
              left, so its record is the conservative read of the same
              hypothesis. Its global lead over MODEL is NCAA_M-concentrated
              (issue #332); do not read it as a global flip signal.

  Cold-start admission (issue #333, from 2027-01-01): a league whose
  walk-forward prior holds fewer than 100 graded legs enters no card at
  all -- at that sample size no cell read means anything, yet CBA's cold
  start placed 13 tickets at -19.2%. Held-off lanes are named on the card
  with their counts.

  The cards can place a ticket whenever qualifying timely legs exist;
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
  silent. Each dated file states that day's tickets, how they turned out, and
  that card's running total through the day; the same totals for today, across
  every card and slate, are ``localdata/magolide/auto_ticket_performance.txt``.
  Both are read back off the dated cards themselves -- never re-derived from the
  frozen pick state, which forgets the oldest slates after about eight days.

  The cell evidence ``cell_stats`` needs suffers the same forgetting: the pool
  is a sliding window, so a cell's n rises and falls with retention instead of
  growing. ``localdata/magolide/cell_ledger.jsonl`` is the durable copy: an
  append-only JSONL of every eligible leg the pool has held, including the
  devigged market probability the picks cards never carry. From ``LEDGER_START``
  on, a card's prior is the merged, deduped graded legs of the pool AND the
  ledger, so a cell's n only grows.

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
from scripts.clv_gate_report import _PICK, _pick_line, card_badges, card_closes, card_grades  # noqa: E402

TICKET_DIR = "magolide"
#: A cell is read as "proven" only at z >= 3 (one-sided, ~p 0.001). Twenty
#: cells are looked at every day, and the best of twenty noise reads sits
#: around z 1.9 on its own, so a 95 % bar would "prove" an edge to order.
_VERDICT_Z = 3.0
_OUTCOME_SD_PP = 50.0
#: Fewer graded legs than this and a cell has no read at all.
_MIN_CELL_LEGS = 10
#: The slate date the cell-evidence ledger becomes authoritative: the first
#: card date whose prior is built from the pool AND the ledger. Every card
#: dated before it keeps the pool-only prior it was composed under, so
#: re-rendering or backfilling those dates reproduces them byte for byte.
#: The ledger itself starts accumulating on every ``--write`` from the day
#: this change ships; its first full effect is on the 12-16 card. If this
#: ships later than 12-16, move it to the first date whose card is composed
#: after the merge -- never to a date whose card is already committed.
LEDGER_START = "2026-12-16"
#: Cold-start admission (issue #333, adopted 2027-01-01): from this date a
#: league's legs may not enter any ticket card until the lane has at least
#: ``COLD_START_MIN_PRIOR_LEGS`` graded legs in the walk-forward prior
#: (pool + ledger, earlier dates only). Below 100 legs a cell's class-edge
#: standard error exceeds ~5pp even at p=0.5, so no read the card prints
#: about that lane means anything -- yet CBA's cold-start window placed 13
#: tickets at -19.2% before its own bands closed. Held-off leagues are
#: named on the card with their counts, never silently dropped. Dates
#: before the start keep the admission they were composed under, byte for
#: byte (the LEDGER_START discipline).
COLD_START_START_DATE = "2027-01-01"
COLD_START_MIN_PRIOR_LEGS = 100
#: Claimed-edge slopes (issue #332) are printed per league once the prior
#: holds at least this many graded legs for that league.
EDGE_SLOPE_MIN_LEGS = 100
#: The ledger file, under ``TICKET_DIR``: one JSON object per line, the exact
#: fields ``cell_stats`` consumes plus the identity tuple. Written on every
#: ``--write``; never pruned by this module.
LEDGER_FILE = "cell_ledger.jsonl"
#: The freezes a day, by name and the ``Rule`` field holding their hour (hours
#: after 00:00 UTC of the slate date; 24 is 00:00 UTC next day). A card places
#: one acca per freeze, from the legs frozen by that hour and still to tip
#: after it, so the acca was genuinely placeable at that hour and never
#: changes after it.
#
#: This is the grid every card already on file was composed under: four slots.
#: It is kept, not deleted, because a leg is seatable only when a freeze falls
#: between the moment it froze and the moment it tipped, and re-seating a
#: committed card under a grid it was not placed under would invent tickets
#: that no one could have placed at the time.
FREEZES: Tuple[Tuple[str, str], ...] = (
    ("midday", "midday_freeze_hour"), ("afternoon", "afternoon_freeze_hour"),
    ("evening", "evening_freeze_hour"), ("late", "late_freeze_hour"))

#: The denser grid, and the date it starts. Evidence (2026-12-20): of the 912
#: priced full-game ``ELIGIBLE_CLEAN`` legs the lanes froze between 12-06 and
#: 12-20, the four-slot grid could seat only 369 (40 %). The lanes freeze a leg
#: two hours before its tip, so the two long gaps -- 15:00 to 23:00 UTC, and
#: everything after the 24:00 slot -- orphaned most of a slate: the US afternoon
#: and evening waves tip between them. Adding 18:00, 22:00 and 02:00 next day
#: seats 544 (60 %), and freeze-slots that hold a placeable leg rise from 2.8
#: to 4.5 a day. Freeze-slots are the ticket ceiling -- one ticket per card per
#: freeze -- so this is the change that yields more auto-tickets; every added
#: ticket is still a frozen, priced, pre-tip record.
#:
#: Apply it from the first date whose card is composed after this ships.
#: Moving it earlier re-renders a committed card; moving it later only delays
#: the evidence.
FREEZE_GRID_START = "2026-12-21"
FREEZES_DENSE: Tuple[Tuple[str, str], ...] = (
    ("midday", "midday_freeze_hour"), ("afternoon", "afternoon_freeze_hour"),
    ("us_afternoon", "us_afternoon_freeze_hour"), ("us_evening", "us_evening_freeze_hour"),
    ("evening", "evening_freeze_hour"), ("late", "late_freeze_hour"),
    ("overnight", "overnight_freeze_hour"))


def freeze_grid(date: str) -> Tuple[Tuple[str, str], ...]:
    """The freeze grid a card dated ``date`` is composed under.

    Dates are ISO ``YYYY-MM-DD``, so the comparison is the calendar's.
    """
    return FREEZES_DENSE if date >= FREEZE_GRID_START else FREEZES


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
    # The four freezes of the grid committed cards carry, in hours after 00:00
    # UTC of the slate date. Midday is the Asian/Oceanian slate (it tips around
    # 11:00-13:00 UTC); afternoon at 15:00 captures a recurring 15:00-cutoff /
    # 17:00-tip European slate; evening is the first wave of the US
    # night slate (lines post two hours before a 00:00-01:00 UTC tip); late
    # is its second wave, the games tipping 02:00-04:00 UTC, frozen by 00:00
    # UTC next day (24). The three below close the gaps that grid left, from
    # ``FREEZE_GRID_START`` on: the US afternoon wave (18:00), its evening
    # (22:00, ahead of the 23:00 slot so a leg frozen 22:00-23:00 still gets
    # one), and tips after midnight (26:00, 02:00 UTC next day).
    midday_freeze_hour: int = 10
    afternoon_freeze_hour: int = 15
    us_afternoon_freeze_hour: int = 18
    us_evening_freeze_hour: int = 22
    evening_freeze_hour: int = 23
    late_freeze_hour: int = 24
    overnight_freeze_hour: int = 26

    def grid_for(self, date: str) -> Tuple[Tuple[str, str], ...]:
        """The freeze grid this rule uses for a card dated ``date``."""
        return freeze_grid(date)

    def freeze_at(self, name: str, date: str) -> datetime:
        """The freeze's instant: its hour after 00:00 UTC on the slate date."""
        field = dict(self.grid_for(date))[name]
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


def claimed_edge_slopes(prior_legs: List[dict]) -> Dict[str, Dict[str, float]]:
    """Per-league OLS slope of realised residual on claimed edge (issue #332).

    Residual is ``grade - p_market`` and claimed edge is ``p - p_market``,
    both in probability units. A slope near 0 says the model's claimed edge
    carries no information; a significantly negative slope says ranking by
    it selects the model's most overconfident legs (the MODEL card's known
    failure mode in NCAA_M, slope -0.56 +/- 0.38 on the Dec/Jan census,
    against +0.29 +/- 0.33 pooled over the other leagues -- so the global
    INVERTED result is an NCAA_M phenomenon, not a licence to flip the
    ranking everywhere). Returned per league with its standard error for
    leagues holding at least ``EDGE_SLOPE_MIN_LEGS`` graded prior legs.
    Diagnostic only: no card selection reads this until a league's slope
    confidence interval excludes 0 at n >= 200 (pre-registered bar).
    """

    by_league: Dict[str, List[dict]] = defaultdict(list)
    for leg in prior_legs:
        if leg.get("grade") is None or leg.get("p_market") is None or leg.get("edge") is None:
            continue
        by_league[str(leg["league"])].append(leg)
    out: Dict[str, Dict[str, float]] = {}
    for league in sorted(by_league):
        legs = by_league[league]
        n = len(legs)
        if n < EDGE_SLOPE_MIN_LEGS:
            continue
        xs = [float(leg["edge"]) / 100.0 for leg in legs]
        ys = [float(leg["grade"]) - float(leg["p_market"]) for leg in legs]
        mean_x = sum(xs) / n
        mean_y = sum(ys) / n
        sxx = sum((x - mean_x) ** 2 for x in xs)
        if sxx <= 0.0:
            continue
        sxy = sum((x - mean_x) * (y - mean_y) for x, y in zip(xs, ys))
        slope = sxy / sxx
        intercept = mean_y - slope * mean_x
        resid_ss = sum((y - (intercept + slope * x)) ** 2 for x, y in zip(xs, ys))
        if n > 2:
            se = math.sqrt((resid_ss / (n - 2)) / sxx)
        else:
            se = float("inf")
        out[league] = {"slope": slope, "se": se, "n": float(n)}
    return out


def load_pool(
    localdata: Path, grades: dict, *, probability: str, rule: Rule, closes: Optional[dict] = None,
    badges: Optional[dict] = None,
) -> Tuple[Dict[str, List[dict]], int]:
    """date -> eligible legs with card grades (and closing quotes, when given) attached.

    Legs claiming more value than ``rule.max_claimed_ev`` are dropped
    (counted). With ``badges``, each leg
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
                    # A pick's identity carries its slate date; see clv_gate_report._card_results.
                    key = (league, date, row.get("home"), row.get("away"), market, selection,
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
                        "badge": badges.get(key),
                        "close": closes.get(key),
                    })
    return {date: legs for date, legs in pool.items()}, implausible


#: The fields one ledger entry carries: exactly what ``cell_stats`` consumes
#: (``league``/``market``/``game``/``edge`` from p-p_market/``grade``/
#: ``p_market``) plus the identity tuple and the price the leg was frozen at.
#: ``line`` is stored pick-referenced -- the same value the identity tuple in
#: ``card_grades`` and ``_pick_line`` already use -- so the stored tuple IS the
#: dedup key. ``p_market`` is the devigged market probability, which the picks
#: cards never print: without the ledger it is unrecoverable once the pick
#: state rotates the leg away.
_LEDGER_FIELDS = ("league", "date", "home", "away", "market", "selection", "line", "game",
                  "p", "p_market", "price", "grade")


def _ledger_key(league: str, date: str, home: Any, away: Any, market: str, selection: str,
                pick_line: Any) -> Tuple[str, str, Any, Any, str, str, Any]:
    """The dedup key of one leg: the same tuple ``card_grades`` builds from its cards."""
    return (league, date, home, away, market, selection, pick_line)


def _pool_leg_key(leg: dict) -> Tuple[str, str, Any, Any, str, str, Any]:
    """The dedup key of a live pool leg (its stored ``line`` is the frozen, pick-side line)."""
    return _ledger_key(leg["league"], leg["date"], leg["home"], leg["away"], leg["market"],
                       leg["selection"], _pick_line(leg.get("line"), leg["market"], leg["selection"]))


def _ledger_entry(leg: dict) -> dict:
    """A copy of the leg's ledger fields, never the live object (``compose`` mutates legs)."""
    entry = {field: leg.get(field) for field in _LEDGER_FIELDS}
    entry["line"] = _pick_line(leg.get("line"), leg["market"], leg["selection"])
    for field in ("p", "p_market", "price"):
        entry[field] = float(entry[field]) if entry[field] is not None else None
    entry["grade"] = float(entry["grade"]) if entry.get("grade") is not None else None
    return entry


def _ledger_leg(entry: dict) -> dict:
    """A prior leg rebuilt from a ledger entry: everything ``cell_stats`` reads."""
    p_market = float(entry["p_market"])
    p = float(entry["p"]) if entry.get("p") is not None else p_market
    grade = float(entry["grade"]) if entry.get("grade") is not None else None
    return {
        "league": entry["league"], "date": entry["date"], "home": entry["home"], "away": entry["away"],
        "market": entry["market"], "selection": entry["selection"], "line": entry["line"],
        "game": entry["game"], "p": p, "p_market": p_market, "price": float(entry["price"]),
        "grade": grade, "edge": (p - p_market) * 100.0,
    }


def cell_ledger_path(localdata: Path) -> Path:
    return Path(localdata) / TICKET_DIR / LEDGER_FILE


def load_cell_ledger(localdata: Path) -> List[dict]:
    """The ledger's entries, in file order. Degrades, never raises: a missing or
    empty ledger is no evidence, a malformed or truncated line is skipped with a
    warning on stderr (a killed write loses at most its last line, and the next
    ``--write`` rewrites the whole file), an entry missing a field is skipped the
    same way. A duplicated identity keeps the last line, and is collapsed back
    to one line on the next write."""
    path = cell_ledger_path(localdata)
    try:
        text = path.read_text(encoding="utf-8")
    except OSError:
        return []
    entries: List[dict] = []
    for number, raw in enumerate(text.splitlines(), 1):
        if not raw.strip():
            continue
        try:
            entry = json.loads(raw)
        except ValueError:
            print(f"warning: {path}:{number}: skipping malformed ledger line", file=sys.stderr)
            continue
        if not isinstance(entry, dict) or any(field not in entry for field in _LEDGER_FIELDS):
            print(f"warning: {path}:{number}: skipping incomplete ledger entry", file=sys.stderr)
            continue
        for field in ("p", "p_market", "price", "grade", "line"):
            value = entry.get(field)
            entry[field] = float(value) if value is not None else None
        entries.append(entry)
    return entries


def merged_cell_ledger(pool: Dict[str, List[dict]], ledger_entries: List[dict],
                       grades: Optional[dict] = None) -> List[dict]:
    """One entry per identity: the pool's legs (freshest) over the ledger's, plus
    the ledger-only entries with their grades refreshed from the cards.

    Pool legs win on every field: they carry the current grade and the current
    frozen quote. A leg present in both is stored once, under the pool's values.
    A leg the pool has rotated away keeps its ledger line, and its grade is
    refreshed from ``grades`` when the pick cards still answer for it (a pick
    present on a card but graded a push or a void maps to ``None`` here exactly
    as it does in ``card_grades``; an identity no card mentions keeps the grade
    the ledger already recorded).
    """
    merged: Dict[Tuple, dict] = {}
    for entry in ledger_entries:
        merged[_ledger_key(entry["league"], entry["date"], entry["home"], entry["away"],
                           entry["market"], entry["selection"], entry["line"])] = entry
    pool_legs: List[dict] = [leg for legs in pool.values() for leg in legs]
    pool_keys = set()
    for leg in pool_legs:
        key = _pool_leg_key(leg)
        pool_keys.add(key)
        merged[key] = _ledger_entry(leg)
    if grades:
        for key, entry in merged.items():
            if key not in pool_keys and key in grades:
                entry["grade"] = grades[key]
    return list(merged.values())


def write_cell_ledger(localdata: Path, pool: Dict[str, List[dict]], grades: dict,
                      ledger_entries: Optional[List[dict]] = None) -> int:
    """Rewrite the ledger from the pool over the previous ledger, deterministically.

    Idempotent by construction: entries carry no timestamp, each is serialised
    with a stable key order, and the lines are sorted, so two ``--write`` runs
    over the same evidence produce byte-identical files. Returns the entry count.
    """
    entries = merged_cell_ledger(pool, ledger_entries if ledger_entries is not None
                                 else load_cell_ledger(localdata), grades)
    lines = sorted(json.dumps({field: entry[field] for field in _LEDGER_FIELDS},
                              sort_keys=True, ensure_ascii=False) for entry in entries)
    path = cell_ledger_path(localdata)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + ("\n" if lines else ""), encoding="utf-8")
    return len(lines)


#: A "banker" is a favourite the market prices at this or more.
BANKER_MIN_P = 0.60


@dataclass(frozen=True)
class CardSpec:
    key: str
    title: str
    rule: str  # the one line the card prints under its title
    max_legs: Optional[int] = None  # None: the rule's cap


#: Active cards pick in this order, and no game appears on two tickets:
#: proven edge first, then the model's confidence, then market favourites,
#: then INVERTED -- MODEL's mirror -- last. INVERTED composes from the games
#: the others left but claims only into its own ledger, so it cannot move any
#: other card's ticket at any freeze.
#: The cards may place paper tickets whenever timely qualifying legs
#: exist; EDGE never bets without evidence. Ticket records are accountability,
#: not reliable edge estimates; the search for an edge runs on picks (the cell
#: reads and closing line below), not on tickets.
CARDS = (
    CardSpec("edge", "EDGE", "only legs whose league/market has proven an edge over the market; otherwise no bet"),
    CardSpec("model", "MODEL", "the model's most confident calls, one per game, up to 5 legs, combined odds ≤ 5.00"),
    CardSpec("banker", "BANKER", f"a market baseline, not a model: favourites at {BANKER_MIN_P:.0%}+ market chance, 3 per ticket, expected to lose the vig", max_legs=3),
    CardSpec("inverted", "INVERTED", "MODEL's mirror: the model's least confident calls (largest negative claimed edge), one per game, up to 5 legs, combined odds ≤ 5.00; picks last from the games the other cards left"),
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
    elif spec.key == "inverted":
        # MODEL's mirror: the smallest claimed edge first. Same caps, same
        # timing, same one-per-game rule -- only the ranking flips.
        threshold, rank, keep = None, (lambda leg: leg["edge"]), (lambda leg: True)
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
    return {2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven", 8: "eight"}.get(n, str(n))


def _freeze_label(hour: int) -> str:
    """A freeze hour after 00:00 UTC of the slate date as text, marking a next-day hour."""
    clock = f"{hour % 24:02d}:00"
    return f"{clock} UTC next day" if hour >= 24 else f"{clock} UTC"


def walk_forward(pool: Dict[str, List[dict]], rule: Rule, ledger_legs: Optional[List[dict]] = None) -> List[dict]:
    """Compose every card at every freeze for every date in order; the cell statistics
    and the controller see only graded legs of earlier dates.

    From ``LEDGER_START`` on, a date's prior also takes the graded legs the cell
    ledger holds for earlier dates (``ledger_legs``), deduped by the identity
    tuple: a leg the pool still holds is counted from the pool alone, so the
    merge can only add evidence the pool has already forgotten, never double
    count a leg both hold. A card dated before ``LEDGER_START`` sees the
    pool-only prior it was composed under, byte for byte.

    A freeze at hour H takes only legs frozen by H and still to tip after it,
    so each acca was placeable at H and is fixed from H on. Within a date no
    game is on two tickets: the cards pick in ``CARDS`` order at each freeze,
    from the games the earlier freezes left. INVERTED is read-only against
    that shared ledger: it composes from the same leftovers but claims only
    into its own one-game-per-date set, so adding it can never move another
    card's ticket at any later freeze.
    """
    leg_profits: List[float] = []
    prior: List[dict] = []
    prior_keys: set = set()
    ledger_by_date: Dict[str, List[dict]] = defaultdict(list)
    for entry in ledger_legs or []:
        leg = _ledger_leg(entry)
        if leg["grade"] is None:
            # Graded legs only: cell_stats has never counted anything else. The
            # card date, not the leg date, gates the ledger (see below): the
            # ledger's seed holds pre-LEDGER_START slates, and they are exactly
            # the evidence a later card must not lose.
            continue
        ledger_by_date[leg["date"]].append(leg)
    record: List[dict] = []
    for date in sorted(pool):
        if date >= LEDGER_START:
            for earlier in sorted(ledger_by_date):
                if earlier >= date:
                    break
                for leg in ledger_by_date[earlier]:
                    key = _ledger_key(leg["league"], leg["date"], leg["home"], leg["away"],
                                      leg["market"], leg["selection"], leg["line"])
                    if key not in prior_keys:
                        prior.append(leg)
                        prior_keys.add(key)
        stats = cell_stats(prior, rule.edge_prior_sd)
        a = controller_multiplier(leg_profits, rule)
        # Cold-start admission (issue #333): from COLD_START_START_DATE a
        # league needs COLD_START_MIN_PRIOR_LEGS graded prior legs before
        # its legs may enter any card. Held-off leagues are recorded on the
        # date record so the card names them instead of dropping them.
        prior_counts: Dict[str, int] = defaultdict(int)
        for prior_leg in prior:
            prior_counts[str(prior_leg["league"])] += 1
        admitted_leagues = (
            {
                league
                for league, count in prior_counts.items()
                if count >= COLD_START_MIN_PRIOR_LEGS
            }
            if date >= COLD_START_START_DATE
            else None
        )
        cold_start_held = {
            str(leg["league"]): prior_counts.get(str(leg["league"]), 0)
            for leg in pool[date]
            if admitted_leagues is not None and str(leg["league"]) not in admitted_leagues
        }
        used_games: set = set()
        inverted_used: set = set()
        cards: Dict[str, dict] = {spec.key: {"tickets": []} for spec in CARDS}
        freezes: Dict[str, dict] = {}
        for freeze, _field in rule.grid_for(date):
            at = rule.freeze_at(freeze, date)
            open_at = [leg for leg in pool[date] if leg["game"] not in used_games and _frozen_before_and_tipping_after(leg, at) and (admitted_leagues is None or str(leg["league"]) in admitted_leagues)]
            freezes[freeze] = {"utc": _freeze_label(getattr(rule, _field)), "legs": len(open_at)}
            for spec in CARDS:
                candidates = open_at
                if spec.key == "inverted":
                    candidates = [leg for leg in open_at if leg["game"] not in inverted_used]
                chosen, combined, _ = compose(candidates, stats, rule, spec, a)
                if len(chosen) == 1 and not rule.allow_singles:
                    continue
                if not chosen:
                    continue
                cards[spec.key]["tickets"].append(
                    {"freeze": freeze, "legs": chosen, "combined": combined, "profit": settle(chosen, combined)}
                )
                if spec.key == "inverted":
                    inverted_used.update(leg["game"] for leg in chosen)
                    continue
                used_games.update(leg["game"] for leg in chosen)
                open_at = [leg for leg in open_at if leg["game"] not in used_games]
        for ticket in cards["edge"]["tickets"]:
            if ticket["profit"] is not None:
                leg_profits.extend(leg_profit(leg) for leg in ticket["legs"])
        for leg in pool[date]:
            leg.setdefault("ev", leg["p_market"] * leg["price"] - 1.0)
        positive = sum(1 for leg in pool[date] if leg["ev"] > 0.0)
        record.append({"date": date, "a": a, "cards": cards, "freezes": freezes, "positive": positive,
                       "pool": len(pool[date]), "stats": stats, "threshold": a * rule.min_ev,
                       "ledger_prior": date >= LEDGER_START and ledger_legs is not None,
                       "cold_start": cold_start_held,
                       "edge_slopes": claimed_edge_slopes(prior)})
        for leg in pool[date]:
            if leg["grade"] is None:
                continue
            prior.append(leg)
            prior_keys.add(_pool_leg_key(leg))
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


_MARKED_LEG = re.compile(r"\s{2}· (✅ WIN|❌ LOSS|➖ PUSH|⚪ VOID|⏳ PENDING)$")
#: A placed ticket's header: its freeze, its leg count, its combined odds, its stake, its result.
_TICKET_LINE = re.compile(r"^  (?:(midday|afternoon|evening|late) · )?(\d+) legs? @ \d+\.\d{3} · \d+\.\d{3}u · RESULT ")
#: The line that closes a card's block. Cards composed before this printed a
#: window-wide ``RECORD``; a dated card now states its own day.
_DAY_LINE = re.compile(r"^  (?:RECORD|DAY)\s")
#: The line that states a card's running total through the date of the card it sits on.
_BANK_LINE = re.compile(r"^  BANK\s")
#: The result a ticket line already prints, with or without the lane cards' mark.
_PRINTED_RESULT = re.compile(r"RESULT (?:[✅❌⏳➖] )?(WON|LOST|PUSH|pending)(?: ([+-]\d+\.\d{3})u)?")
_LEG_PRICE = re.compile(r"@(\d+\.\d{3})")
#: The matchup-and-pick tail of a rendered leg line, once the lane field is taken off the front.
_MATCHUP_PICK = re.compile(
    r"^(?P<home>.+?) vs (?P<away>.+?)\s{2,}(?P<market>MONEYLINE|SPREAD|TOTAL)(?: (?P<line>[+-]?\d+(?:\.\d+)?))?"
    r" (?P<sel>HOME|AWAY|OVER|UNDER)\s+@\d+\.\d{3}\s{2}(?P<book>.+)$"
)


def _leg_key(text: str, date: str, lanes: List[str]) -> Optional[Tuple[tuple, float]]:
    """The grade key and the frozen price a rendered leg line came from, or None if unreadable."""
    body = _MARKED_LEG.sub("", text[2:])
    lane = next((name for name in lanes if body.startswith(name)), None)
    found = _MATCHUP_PICK.match(body[len(lane):].lstrip()) if lane else None
    price = _LEG_PRICE.search(text)
    if found is None or price is None:
        return None
    market, sel = found["market"].lower(), found["sel"].lower()
    # The card prints the line pick-referenced already, which is the key's convention too.
    key = (lane, date, found["home"].strip(), found["away"].strip(), market, sel,
           float(found["line"]) if found["line"] else None)
    return key, float(price.group(1))


def _ticket_profit(legs: List[Tuple[float, Optional[str]]]) -> Optional[float]:
    """A printed ticket's profit from the marks beside its legs; None while any leg is open."""
    marks = [mark for _price, mark in legs]
    if any(mark is None for mark in marks):
        return None
    if "❌ LOSS" in marks:
        return -1.0
    multiplier = 1.0
    for price, mark in legs:
        multiplier *= price if mark == "✅ WIN" else 1.0  # a push or a void returns its stake
    return round(multiplier - 1.0, 3)


def _printed_profit(text: str) -> Optional[float]:
    """The profit a ticket line already states, or None while it prints no settled result.

    A receipt is not re-derived: once a ticket prints a settled result, that is
    what it returned, and only a ticket still printed open is settled from its legs.
    """
    found = _PRINTED_RESULT.search(text)
    return float(found.group(2)) if found and found.group(2) else None


def _result_text(profit: Optional[float]) -> str:
    """The result a ticket line prints, with the same mark the lane cards use."""
    if profit is None:
        return "⏳ pending"
    word = "WON" if profit > 0 else ("LOST" if profit < 0 else "PUSH")
    return f"{'✅' if profit > 0 else ('❌' if profit < 0 else '➖')} {word} {profit:+.3f}u"


def _day_line(profits: List[Optional[float]]) -> str:
    """A card's own day: what it placed and how that turned out, all of it printed above it."""
    if not profits:
        return "  DAY     no tickets"
    settled = [profit for profit in profits if profit is not None]
    wins = sum(1 for profit in settled if profit > 0)
    return (f"  DAY     {len(profits)} ticket{'s' if len(profits) != 1 else ''} · {wins} won, "
            f"{len(settled) - wins} lost, {len(profits) - len(settled)} open · net {sum(settled):+.3f}u")


def _bank_line(bank: float) -> str:
    """A card's running total: 100 + every settled ticket on this card up to this day.

    Read off the cards, never re-derived from the pick state, so it can only move
    when a leg on this card or an earlier one settles. A card states the total as
    at its own date; ``auto_ticket_performance.txt`` states it for today.
    """
    return f"  BANK    {bank:.3f}u · every settled ticket on this card to this day"


def _settle_lines(
    lines: List[str], date: str, badges: dict, lanes: List[str],
    banks: Optional[Dict[str, float]] = None,
) -> Tuple[List[str], Dict[str, List[dict]]]:
    """One card's lines settled from the grades, and the tickets it prints, card key -> tickets.

    ``banks`` maps a card key to its running total through ``date``; without it
    the page is read for its tickets only and no bank line is written.
    """
    out = list(lines)
    legs: Dict[int, Tuple[float, Optional[str]]] = {}
    for index, text in enumerate(out):
        if not (text.startswith("  ") and " vs " in text and "@" in text):
            continue
        parsed = _leg_key(text, date, lanes)
        if parsed is None:
            continue
        key, price = parsed
        badge = badges.get(key)
        legs[index] = (price, badge)
        if badge is None:
            continue
        if _MARKED_LEG.search(text):
            if text.endswith(PENDING_BADGE):  # the lane card has settled it since
                out[index] = text[: -len(PENDING_BADGE)] + badge
        else:
            out[index] = f"{text}  · {badge}"
    settled: List[str] = []
    printed: Dict[str, List[dict]] = {}
    section: Optional[str] = None
    place: List[Optional[float]] = []
    ticket: Optional[List] = None

    def close_ticket() -> None:
        nonlocal ticket
        if ticket is None:
            return
        index, freeze, count, legs_printed = ticket
        profit = _printed_profit(settled[index])
        if profit is None and len(legs_printed) == count:
            profit = _ticket_profit(legs_printed)
        place.append(profit)
        if section is not None:
            printed.setdefault(section, []).append({"freeze": freeze, "legs": count, "profit": profit})
        # The result tail is always restated, so a page composed before the marks
        # existed reads like one composed after them, and a repeat pass changes nothing.
        settled[index] = re.sub(r"RESULT .*$", f"RESULT {_result_text(profit)}", settled[index])
        ticket = None

    for index, text in enumerate(out):
        header = _TICKET_LINE.match(text)
        title = next((spec for spec in CARDS if text.startswith(f"{spec.title} · ")), None)
        if title is not None:
            close_ticket()
            section = title.key
        elif _BANK_LINE.match(text):
            continue  # restated after the day line it follows
        elif header is not None:
            close_ticket()
            ticket = [len(settled), str(header.group(1) or "-"), int(header.group(2)), []]
        elif index in legs and ticket is not None:
            ticket[3].append(legs[index])
        elif _DAY_LINE.match(text):
            close_ticket()
            settled.append(_day_line(place))
            if banks is not None and section in banks:
                settled.append(_bank_line(banks[section]))
            place = []
            continue
        settled.append(out[index])
    close_ticket()
    return settled, printed


def _dated_cards(localdata: Path) -> List[Path]:
    """The dated cards only: ``auto_ticket_performance.txt`` is the running total, not a slate."""
    return sorted((localdata / TICKET_DIR).glob("auto_ticket_????-??-??.txt"))


def _lanes(localdata: Path) -> List[str]:
    """Lane directory names, longest first: "nba_g_league" before "nba"."""
    return sorted((p.name for p in localdata.iterdir() if p.is_dir() and p.name != TICKET_DIR),
                  key=len, reverse=True)


def _ledger(localdata: Path, badges: dict, lanes: List[str]) -> Dict[str, Dict[str, List[dict]]]:
    """date -> card key -> the tickets that card printed, read back off the cards themselves."""
    ledger: Dict[str, Dict[str, List[dict]]] = {}
    for path in _dated_cards(localdata):
        date = path.stem.rsplit("_", 1)[-1]
        _lines, printed = _settle_lines(path.read_text(encoding="utf-8").splitlines(), date, badges, lanes)
        ledger[date] = printed
    return ledger


def card_ledger(localdata: Path, badges: dict) -> Dict[str, Dict[str, List[dict]]]:
    """Every dated card's own tickets: date -> card key -> tickets.

    The receipt is the record. A slate is done with the pipeline's frozen pick
    state after about eight days, so re-deriving history from the pool would
    both lose the oldest slates and restate the ones it kept; the cards do not
    move, so the ledger cannot either.
    """
    return _ledger(localdata, badges, _lanes(localdata))


def _running_totals(ledger: Dict[str, Dict[str, List[dict]]]) -> Dict[str, Dict[str, float]]:
    """date -> card key -> 100 + every settled ticket on that card up to and including that date."""
    running = {spec.key: 0.0 for spec in CARDS}
    banks: Dict[str, Dict[str, float]] = {}
    for date in sorted(ledger):
        for spec in CARDS:
            running[spec.key] += sum(ticket["profit"] for ticket in ledger[date].get(spec.key, [])
                                     if ticket["profit"] is not None)
        banks[date] = {key: 100.0 + total for key, total in running.items()}
    return banks


def settle_existing(localdata: Path, badges: dict) -> List[str]:
    """Settle every dated card in place from the grades, and restate its day and bank lines.

    A card is written on its own day and never re-composed: the acca it shows is
    the acca that was placed. What does change is the outcome, so on every tick
    each leg takes the badge its lane card now prints, each ticket the result
    those legs imply, the day line the sum of them, and the bank line the sum of
    that card's settled tickets from its first date to this one. Nothing else on
    the page is touched -- a card cannot re-derive a ticket it did not place --
    so the receipt stays a receipt. A leg no lane card has settled stays open,
    and a settled page is left byte-for-byte as it is. Returns the cards changed.
    """
    lanes = _lanes(localdata)
    banks = _running_totals(_ledger(localdata, badges, lanes))
    changed = []
    for path in _dated_cards(localdata):
        date = path.stem.rsplit("_", 1)[-1]
        lines = path.read_text(encoding="utf-8").splitlines()
        settled, _printed = _settle_lines(lines, date, badges, lanes, banks=banks[date])
        if settled != lines:
            path.write_text("\n".join(settled) + "\n", encoding="utf-8")
            changed.append(path.name)
    return changed


def _closest_lines(stats: Dict[Tuple[str, str], CellStat], limit: int = 3,
                   ledger_start: Optional[str] = None) -> List[str]:
    """The cells nearest to a proven edge. Everything else is noise until it gets there.

    With ``ledger_start`` set (a card dated ``LEDGER_START`` or later), the
    block states its evidence base: the leg and game counts are cumulative
    from the ledger plus the current pool, not a sliding window's remainder.
    """
    lines = []
    if ledger_start:
        legs = sum(s.n for s in stats.values())
        games = sum(s.games for s in stats.values())
        lines.append(f"  evidence  {legs:,} legs / {games:,} games · cumulative since {ledger_start} "
                     f"(cell ledger + current pool)")
    ahead = [(key, s) for key, s in stats.items() if s.n >= _MIN_CELL_LEGS and s.raw_class_edge_pp > 0]
    ahead.sort(key=lambda ks: ks[1].games_to_verdict or 0)
    if not ahead:
        lines.append(f"  none yet: no league/market with {_MIN_CELL_LEGS}+ settled legs is beating the market")
        return lines
    for key, s in ahead[:limit]:
        todo = s.games_to_verdict
        verdict = "proven" if todo == 0 else f"~{todo:,} games to go"
        market = 100.0 * s.market_p
        count = (f"{s.n:>4} legs {s.games:>4} games" if ledger_start
                 else f"{s.games:>4} games")
        lines.append(f"  {' / '.join(key):<22}{count}  hit {market + s.raw_class_edge_pp:.1f}% vs market "
                     f"{market:.1f}% ±{s.raw_class_edge_se:.1f}   {verdict}")
    return lines


def _card_block(record: List[dict], rule: Rule, spec: CardSpec) -> List[str]:
    today = record[-1]
    tickets = today["cards"][spec.key]["tickets"]
    out = [f"{spec.title} · {spec.rule}"]
    shown = [leg for ticket in tickets for leg in ticket["legs"]]
    width = max((len(f"{leg['home']} vs {leg['away']}") for leg in shown), default=0)
    for freeze, _field in rule.grid_for(today["date"]):
        ticket = next((t for t in tickets if t["freeze"] == freeze), None)
        at = today["freezes"][freeze]
        if ticket is None:
            if at["legs"] == 0:
                why = f"nothing frozen by {at['utc']} was still to tip"
            elif spec.key == "banker":
                why = f"no favourite at {BANKER_MIN_P:.0%}+ left"
            elif spec.key == "edge":
                why = "nothing proven yet"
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
    out.append(_day_line([ticket["profit"] for ticket in tickets]))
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


#: The lane card's game header: the matchup always, the KO wall clock when the
#: card prints one. Every published card renders KO as "YYYY-MM-DD HH:MM SAST"
#: (or UTC); a header in any other shape still attributes its legs, which then
#: count as unageable rather than being guessed at.
_MATCHUP_HEADER = re.compile(
    r"^\s*\[.*?\]\s+(?P<home>.+?)\s+vs\s+(?P<away>.+?)\s+·\s+KO\s+(?P<rest>.*)$")
_KO_CLOCK = re.compile(r"^(?P<ko>\d{4}-\d{2}-\d{2} \d{2}:\d{2})\s+(?P<zone>SAST|UTC)\s*$")
#: The lane card's row line: its eligibility bucket, and the pending grade.
_BUCKET = re.compile(r"bucket=(\w+)")
_PENDING_GRADE = re.compile(rf"grade={re.escape(PENDING_BADGE)}")
_LIFECYCLE = re.compile(r"lifecycle=(\w+)")
#: A still-pending leg older than this, in hours, is a straggler a human has to
#: answer: either its result never arrived, or the fixture was postponed,
#: abandoned or voided and no lane recorded that. The lane cards can grade a
#: void (``⚪ VOID`` via forecasting.operator._grade_badge), and explicit
#: postponed/abandoned detection is wired for the two-way providers only; every
#: other lane needs the human decision the audit asks for.
PENDING_AUDIT_DEFAULT_HOURS = 36.0


def pending_audit(localdata: Path, *, max_age_hours: float = PENDING_AUDIT_DEFAULT_HOURS,
                  now: Optional[datetime] = None) -> dict:
    """Read-only straggler scan over the published picks cards.

    A pick's grade lives on its lane card, so the cards are the audit's source:
    every ``bucket=ELIGIBLE_CLEAN`` row still printed ``grade=⏳ PENDING`` whose
    fixture tipped more than ``max_age_hours`` ago. Today's slate is legitimately
    pending and must stay silent; its rows tip inside the threshold. Picks are
    deduped by the same identity the settlement parser uses, first occurrence
    wins, and the report never mutates anything.
    """
    if now is None:
        now = datetime.now(timezone.utc)
    stale: List[dict] = []
    seen: set = set()
    fresh = no_tip = 0
    for path in sorted(glob.glob(str(localdata / "*" / "picks_*.txt"))):
        league = Path(path).parent.name
        if league == TICKET_DIR:
            continue
        date = Path(path).stem.rsplit("_", 1)[-1]
        header = pick = None
        for text in Path(path).read_text(encoding="utf-8").splitlines():
            found = _MATCHUP_HEADER.match(text)
            if found:
                clock = _KO_CLOCK.match(found.group("rest").strip())
                header = {"home": found.group("home").strip(), "away": found.group("away").strip(),
                          "tip": (datetime.fromisoformat(clock.group("ko"))
                                  .replace(tzinfo={"SAST": timezone(timedelta(hours=2)),
                                                   "UTC": timezone.utc}[clock.group("zone")])
                                  .astimezone(timezone.utc) if clock else None)}
                pick = None
                continue
            row = _PICK.match(text)
            if row and header:
                pick = {"market": row.group(1).lower(), "line": row.group(2), "selection": row.group(3).lower()}
                continue
            bucket = _BUCKET.search(text)
            if bucket and pick is not None:
                if bucket.group(1) == "ELIGIBLE_CLEAN" and _PENDING_GRADE.search(text):
                    lifecycle = _LIFECYCLE.search(text)
                    leg = {"league": league, "date": date, "home": header["home"],
                           "away": header["away"], "market": pick["market"],
                           "selection": pick["selection"], "line": pick["line"],
                           "lifecycle": lifecycle.group(1) if lifecycle else "unknown"}
                    key = (leg["league"], leg["date"], leg["home"], leg["away"],
                           leg["market"], leg["selection"], leg["line"])
                    if key not in seen:
                        seen.add(key)
                        tip = header["tip"]
                        if tip is None:
                            no_tip += 1
                        elif (age := (now - tip).total_seconds() / 3600.0) > max_age_hours:
                            leg["tip"], leg["age_hours"] = tip, age
                            stale.append(leg)
                        else:
                            fresh += 1
                pick = None
    stale.sort(key=lambda leg: leg["age_hours"], reverse=True)
    return {"stale": stale, "fresh": fresh, "no_tip": no_tip,
            "max_age_hours": max_age_hours, "now": now}


def format_pending_audit(report: dict) -> str:
    """The audit's page: each straggler, the human decision it needs, one total line."""
    threshold = report["max_age_hours"]
    lines = [f"PENDING AUDIT  ELIGIBLE_CLEAN picks still {PENDING_BADGE} with a tip more than "
             f"{threshold:g}h old (now {report['now'].strftime('%Y-%m-%dT%H:%M:%SZ')})"]
    for leg in report["stale"]:
        pick = leg["market"].upper() + (f" {leg['line']}" if leg["line"] else "") + f" {leg['selection'].upper()}"
        lines.append(f"  {leg['league']:<22}{leg['date']}  {leg['home']} vs {leg['away']}"
                     f"{' ' * max(1, 52 - len(leg['home']) - len(leg['away']))}{pick:<20}"
                     f"age {leg['age_hours']:.1f}h  lifecycle={leg['lifecycle']}")
    if report["stale"]:
        # The three adapters that map an explicit postponed/abandoned status:
        # bcl (basketball_champions_league), bal (basketball_africa_league) and
        # fiba_euroleague_w (euroleague_w). Every other lane reports no such
        # status, so a fixture of theirs that never finished stays pending until
        # a human records the result or the void -- which is why this line names
        # them instead of saying "some lanes".
        lines.append("  needs a human decision: a postponed, abandoned or voided fixture stays "
                     f"{PENDING_BADGE} forever; the lane can grade it ⚪ VOID once one records that, and "
                     "an explicit postponed/abandoned status is read only for basketball_champions_league, "
                     "basketball_africa_league and euroleague_w")
    if report["no_tip"]:
        lines.append(f"  not aged (header without a parseable KO time): {report['no_tip']}")
    pending = len(report["stale"]) + report["fresh"]
    lines.append(f"  total: {len(report['stale'])} stale of {pending} pending · "
                 f"{report['fresh']} within {threshold:g}h · {report['no_tip']} with no tip time")
    return "\n".join(lines)


def performance_text(ledger: Dict[str, Dict[str, List[dict]]]) -> str:
    """The running total the dated cards cannot carry, read back from the cards themselves.

    A card states only its own day, so the bank needs one place of its own. It
    is the sum of every ticket printed on every dated card in the repository:
    a card never moves, so the only thing that can change this number is a leg
    settling. The window is therefore the cards on disk, and the page says so
    rather than presenting a retention-bounded re-derivation as a bank.
    """
    dates = sorted(ledger)
    title = "MA GOLIDE AUTO TICKET PERFORMANCE"
    # No generation timestamp: an otherwise unchanged tick must not produce a new
    # Git blob. The window's own end says how current the page is.
    out = [title, "=" * len(title), "",
           f"window   {dates[0]} .. {dates[-1]} · {len(dates)} dated card{'s' if len(dates) != 1 else ''} · "
           f"read back from the cards themselves", "",
           f"{'card':<9}{'tickets':>8}{'won':>5}{'lost':>6}{'open':>6}{'net':>11}{'bank':>11}"]
    for spec in CARDS:
        tickets = [ticket for date in dates for ticket in ledger[date].get(spec.key, [])]
        settled = [ticket["profit"] for ticket in tickets if ticket["profit"] is not None]
        wins = sum(1 for profit in settled if profit > 0)
        out.append(f"{spec.title:<9}{len(tickets):>8}{wins:>5}{len(settled) - wins:>6}"
                   f"{len(tickets) - len(settled):>6}{sum(settled):>+10.3f}u{100 + sum(settled):>10.3f}u")
    out += ["", "by slate", f"{'date':<12}" + "".join(f"{spec.title:>16}" for spec in CARDS)]
    for date in dates:
        cells = []
        for spec in CARDS:
            settled = [ticket["profit"] for ticket in ledger[date].get(spec.key, []) if ticket["profit"] is not None]
            cells.append(f"{sum(settled):>+15.3f}u" if settled else f"{'-':>16}")
        out.append(f"{date:<12}" + "".join(cells))
    open_tickets = [(date, spec, ticket) for date in dates for spec in CARDS
                    for ticket in ledger[date].get(spec.key, []) if ticket["profit"] is None]
    out.append("")
    if open_tickets:
        out.append("open tickets")
        for date, spec, ticket in open_tickets:
            out.append(f"  {date}  {spec.title:<9}{ticket['freeze']} · {ticket['legs']} leg"
                       f"{'s' if ticket['legs'] != 1 else ''} · awaiting a grade")
    else:
        out.append("open tickets  none: every placed leg has a grade")
    out += ["",
            "bank is 100 + every settled ticket on the dated cards, so it can only move when a leg",
            "settles. Cards are written once, on their day, and never re-composed: a card states its",
            "own day and this page is what carries the running total."]
    return "\n".join(out) + "\n"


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
        out.extend(_closest_lines(today["stats"],
                                  ledger_start=LEDGER_START if today.get("ledger_prior") else None))
        out.append("")
    slopes = today.get("edge_slopes") or {}
    if slopes:
        out.append("CLAIMED-EDGE SLOPES (prior graded legs, per league; ~0 = claimed edge carries no information)")
        for league in sorted(slopes):
            read = slopes[league]
            slope, se, n = read["slope"], read["se"], int(read["n"])
            if slope + 1.96 * se < 0:
                verdict = "MODEL's confidence ranking is toxic here (issue #332)"
            elif slope - 1.96 * se > 0:
                verdict = "confidence ranking carries signal here"
            else:
                verdict = "no conclusive signal either way"
            out.append(f"  {league}: slope {slope:+.2f} ± {se:.2f} (n={n}) · {verdict}")
        out.append("")
    cold_start = today.get("cold_start") or {}
    if cold_start:
        held = " · ".join(
            f"{league} ({count}/{COLD_START_MIN_PRIOR_LEGS} graded prior legs)"
            for league, count in sorted(cold_start.items())
        )
        out.append(f"COLD START lanes held off the cards until mature (issue #333): {held}")
        out.append("")
    closing = _closing_lines(pool) if pool else []
    if closing:
        out.extend(closing)
        out.append("")
    prior = _measured_prior_sd(today["stats"])
    prior_text = f"τ {rule.edge_prior_sd:.1f} pts is a stated prior (cells so far say ≈{prior:.1f})" if prior is not None else f"τ {rule.edge_prior_sd:.1f} pts is a stated prior"
    out.append(f"TODAY    {today['pool']} eligible leg(s): odds ≥ {rule.min_leg_odds:.2f}, claimed value ≤ "
               f"{rule.max_claimed_ev * 100:.0f}% · edge bar {today['threshold'] * 100:.1f}% (a = {today['a']:.2f}) · {prior_text}")
    grid = rule.grid_for(today["date"])
    clocks = [today["freezes"][freeze]["utc"] for freeze, _field in grid]
    out.append(f"RULES    {_number_word(len(grid))} freezes a day, {', '.join(clocks[:-1])} and {clocks[-1]}: "
               f"each card places at most one paper ticket per freeze from legs frozen by then and still to tip; "
               f"singles allowed, one game per ticket, cards picking in order "
               f"{' → '.join(spec.title for spec in CARDS)} · "
               f"this file is re-composed at every tick; a placed ticket never changes, its result does · "
               f"each card closes with its own day; the running bank is auto_ticket_performance.txt")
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
    parser.add_argument("--us-afternoon-freeze-hour", type=int, default=Rule.us_afternoon_freeze_hour,
                        help="dense grid only (FREEZE_GRID_START on): hours after 00:00 UTC of the slate date (default 18)")
    parser.add_argument("--us-evening-freeze-hour", type=int, default=Rule.us_evening_freeze_hour,
                        help="dense grid only (FREEZE_GRID_START on): hours after 00:00 UTC of the slate date (default 22)")
    parser.add_argument("--evening-freeze-hour", type=int, default=Rule.evening_freeze_hour,
                        help="hours after 00:00 UTC of the slate date (default 23)")
    parser.add_argument("--late-freeze-hour", type=int, default=Rule.late_freeze_hour,
                        help="hours after 00:00 UTC of the slate date (default 24 = 00:00 UTC next day)")
    parser.add_argument("--overnight-freeze-hour", type=int, default=Rule.overnight_freeze_hour,
                        help="dense grid only (FREEZE_GRID_START on): hours after 00:00 UTC of the slate date "
                             "(default 26 = 02:00 UTC next day)")
    parser.add_argument("--backfill", action="store_true", help="print the walk-forward record for every date")
    parser.add_argument("--write", action="store_true", help="write localdata/magolide/auto_ticket_<date>.txt")
    parser.add_argument("--pending-audit", action="store_true",
                        help="print ELIGIBLE_CLEAN picks still pending whose tip is older than "
                             "--pending-threshold-hours, oldest first, then exit (read-only, always exits 0 "
                             "unless --strict finds a straggler)")
    parser.add_argument("--pending-threshold-hours", type=float, default=PENDING_AUDIT_DEFAULT_HOURS,
                        help="pending-audit: hours after tip before a still-pending pick is a straggler (default 36)")
    parser.add_argument("--strict", action="store_true",
                        help="with --pending-audit: exit 1 when a straggler is found (for a future CI gate)")
    parser.add_argument("--settle-existing", "--remark-existing", dest="settle_existing", action="store_true",
                        help="with --write: settle the older dated cards in place from the grades")
    args = parser.parse_args()
    rule = Rule(min_ev=args.min_ev, edge_prior_sd=args.edge_prior_sd, gain=args.gain, a_min=args.a_min, a_max=args.a_max,
                window=args.window, feedback_min=args.feedback_min, max_legs=args.max_legs,
                max_combined=args.max_combined, min_leg_odds=args.min_leg_odds, max_claimed_ev=args.max_claimed_ev,
                allow_singles=args.allow_singles, midday_freeze_hour=args.midday_freeze_hour,
                afternoon_freeze_hour=args.afternoon_freeze_hour,
                us_afternoon_freeze_hour=args.us_afternoon_freeze_hour,
                us_evening_freeze_hour=args.us_evening_freeze_hour,
                evening_freeze_hour=args.evening_freeze_hour, late_freeze_hour=args.late_freeze_hour,
                overnight_freeze_hour=args.overnight_freeze_hour)
    localdata = Path(args.localdata)
    if args.pending_audit:
        # Read-only: the workflow must never start failing because a pick is
        # late, so the default exit code is 0; --strict is the opt-in gate.
        report = pending_audit(localdata, max_age_hours=args.pending_threshold_hours)
        print(format_pending_audit(report))
        if args.strict and report["stale"]:
            sys.exit(1)
        return
    if args.settle_existing:
        if not args.write or os.environ.get("ALLOW_MAGOLIDE_WRITES") != "true":
            sys.exit("refusing to write: --settle-existing needs --write and ALLOW_MAGOLIDE_WRITES=true")
        changed = settle_existing(localdata, card_badges(localdata))
        print(f"settled {len(changed)} card(s): {', '.join(changed)}" if changed else "no card needed settling")
        return
    grades = card_grades(localdata)
    pool, _ = load_pool(localdata, grades, probability=args.probability, rule=rule,
                        closes=card_closes(localdata), badges=card_badges(localdata))
    if not pool:
        print("no eligible frozen legs found")
        return
    record = walk_forward(pool, rule, ledger_legs=load_cell_ledger(localdata))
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
        # The cell-evidence ledger first: built from the pool this run just
        # loaded, merged over the previous ledger, written deterministically
        # so a second identical run leaves the file byte-identical.
        ledger_count = write_cell_ledger(localdata, pool, grades)
        print(f"wrote {cell_ledger_path(localdata)} ({ledger_count} legs)")
        # No lock: the day's file is re-composed at every tick from the legs
        # frozen so far. Honesty is the compose rule -- every ticket drawn only
        # from legs frozen before its first tip -- not the file's timestamp.
        target = localdata / TICKET_DIR / f"auto_ticket_{record[-1]['date']}.txt"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(card, encoding="utf-8")
        print(f"wrote {target}")
        # Every card settles from the same grades on every tick, so no page keeps
        # a mark the lane card has since answered; the running total then reads
        # back off the settled cards.
        badges = card_badges(localdata)
        settled = settle_existing(localdata, badges)
        if settled:
            print(f"settled {len(settled)} card(s): {', '.join(settled)}")
        running = localdata / TICKET_DIR / "auto_ticket_performance.txt"
        running.write_text(performance_text(card_ledger(localdata, badges)), encoding="utf-8")
        print(f"wrote {running}")


if __name__ == "__main__":
    main()
