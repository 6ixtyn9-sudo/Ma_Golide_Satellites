"""Per-cell closing-line (CLV) report over the committed pick lifecycle states.

For every league x market (x surface) cell over priced full-game rows:

  CLV     model p minus devigged market p at freeze, in points, with a
          game-clustered standard error (SEcl) and the lower bound mean - 2 x SEcl
  raw     the same before calibration (raw_probability): the lines baseline,
          i.e. the provider/BPI-anchored cover frequency when one is present
  shrink  calibrated minus raw, in points (what the calibration layer did)
  real    outcome minus devigged market p, joined from the settled pick cards
  to_go   legs still needed for the gate to clear at the current mean and
          spread, and the days that takes at the cell's observed rate
  gate    PASS iff n >= --min-n, lower bound >= --gate-pp, and (where grades
          exist) the realized residual is not negative

When rows carry an earliest quote (``price_move_pp``), a second table reports
the market's movement toward the pick between that quote and the frozen one.

Reads the frozen ``clv_*`` fields; rows frozen before the fields existed are
re-derived with the same function. Stdlib only.

    python3 scripts/clv_gate_report.py [--localdata localdata] [--min-n 100] [--gate-pp 1.0]
"""

from __future__ import annotations

import argparse
import glob
import json
import math
import re
import sys
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from forecasting.clv import CLV_FIELDS, clv_shadow_fields  # noqa: E402

_HEADER = re.compile(r"^\s*\[.*?\]\s+(.+?)\s+vs\s+(.+?)\s+·\s+KO\s")
_PICK = re.compile(r"^\s+(MONEYLINE|SPREAD|TOTAL)\s+full_game(?:\s+([+-]?\d+(?:\.\d+)?))?\s+->\s+(HOME|AWAY|OVER|UNDER)\s+·")
_GRADE = re.compile(r"grade=(✅ WIN|❌ LOSS|➖ PUSH|⚪ VOID)\s+·")
#: A lane card settles a push or a void too, but neither is a win or a loss for
#: the edge and ticket statistics: such a pick carries no grade (None).
_GRADE_VALUE = {"✅ WIN": 1.0, "❌ LOSS": 0.0}
#: The pick's closing two-way price from the same book (``close=1.850/2.050``,
#: ours first), or the number the line closed at when it moved off the pick's
#: own line (``close=line-moved:+2.5``, pick-referenced like the pick line);
#: rendered beside the grade.
_CLOSE = re.compile(r"close=(\d+\.\d{2,3})(?:/(\d+\.\d{2,3}))?|close=line-moved(?::([+-]?\d+(?:\.\d+)?))?")


def _pick_line(line, market: str, selection: str):
    """The card renders spreads pick-referenced (mirrored for away) and totals as the threshold."""
    if line is None:
        return None
    return -float(line) if market == "spread" and selection == "away" else float(line)


def card_grades(localdata: Path) -> dict[tuple, float | None]:
    """(league, date, home, away, market, selection, pick_line) -> 1/0 from settled full-game card lines.

    A pushed or voided pick is settled on its card but is neither: it maps to
    None, like an ungraded pick. Repeat cards of one pick must agree; otherwise
    the pick is dropped.
    """
    return {key: _GRADE_VALUE.get(badge) for key, (badge, _close) in _card_results(localdata).items()}


def card_badges(localdata: Path) -> dict[tuple, str]:
    """The same keys -> the lane card's grade badge verbatim ("✅ WIN", "❌ LOSS", "➖ PUSH", "⚪ VOID").

    What one card prints is what the cross-league card shows beside the leg, so
    the two never disagree about a settled pick.
    """
    return {key: badge for key, (badge, _close) in _card_results(localdata).items()}


def card_closes(localdata: Path) -> dict[tuple, dict]:
    """The same keys -> ``{"price", "opposite_price", "same_line", "line"}`` for settled picks that have a close.

    ``price`` is the pick's closing price at the same book and ``opposite_price``
    the other side's, so the close can be devigged like any quote. When the line
    moved (``same_line`` False) both prices are None and ``line`` is the closing
    number, pick-referenced (positive = more points to the picked side).
    """
    out: dict[tuple, dict] = {}
    for key, (_grade, close) in _card_results(localdata).items():
        if close is None:
            continue
        out[key] = close
    return out


def _card_results(localdata: Path) -> dict[tuple, tuple[str, dict | None]]:
    """One pass over every published card: pick -> (grade badge, close). Repeat cards must agree.

    A pick's identity carries its slate date: the same two teams meet again a
    few days later (a series, a back-to-back), and without the date those two
    games collapse onto one key with opposite grades, so the pick would be
    dropped and could never settle on the cross-league card.
    """
    seen: dict[tuple, list[tuple[float, dict | None]]] = defaultdict(list)
    for path in glob.glob(str(localdata / "*" / "picks_*.txt")):
        league = Path(path).parent.name
        date = Path(path).stem.rsplit("_", 1)[-1]
        game = pick = None
        for text in Path(path).read_text(encoding="utf-8").splitlines():
            header = _HEADER.match(text)
            if header:
                game = (league, header.group(1).strip(), header.group(2).strip())
                continue
            found = _PICK.match(text)
            if found and game:
                line = float(found.group(2)) if found.group(2) else None
                pick = (game[0], date) + game[1:] + (found.group(1).lower(), found.group(3).lower(), line)
                continue
            grade = _GRADE.search(text)
            if grade and pick:
                close = _CLOSE.search(text)
                close_value = None
                if close:
                    if close.group(1):
                        close_value = {"price": float(close.group(1)), "opposite_price": None, "same_line": True, "line": None}
                        if close.group(2):
                            close_value["opposite_price"] = float(close.group(2))
                    else:
                        close_value = {"price": None, "opposite_price": None, "same_line": False,
                                       "line": float(close.group(3)) if close.group(3) else None}
                seen[pick].append((grade.group(1), close_value))
                pick = None
    return {key: values[0] for key, values in seen.items() if all(v == values[0] for v in values)}


def collect_legs(localdata: Path) -> list[dict]:
    """Eligible full-game rows only: the pool the cards can actually bet.

    Rows are frozen per (game, market, selection) per model per book, so one
    game can wear many rows (up to eight have been observed: two model
    variants priced at multiple books, sharing one grade). Counting every
    priced row inflates n as books x models while games -- the unit the
    game-clustered SE is already built on -- stay at the truth, so a cell
    could clear the n floor while a handful of games supply the legs. The
    gate therefore reads the same rows the card composes tickets from
    (ELIGIBLE_CLEAN full-game), and the report prints games beside n so a
    small-game cell cannot hide behind a large leg count.
    """
    grades = card_grades(localdata)
    legs = []
    for path in sorted(glob.glob(str(localdata / "*" / "pick_lifecycle_state.json"))):
        league = Path(path).parent.name
        state = json.loads(Path(path).read_text())
        for date, games in (state.get("frozen_by_date") or {}).items():
            for game_id, game in games.items():
                for row in game.get("rows") or []:
                    if row.get("period") != "full_game" or row.get("bucket") != "ELIGIBLE_CLEAN":
                        continue
                    fields = {key: row.get(key) for key in CLV_FIELDS}
                    if fields["clv_p_market"] is None:
                        fields = clv_shadow_fields(row)
                    if fields["clv_pp"] is None:
                        continue
                    market, selection = str(row.get("market") or ""), str(row.get("selection") or "")
                    legs.append({
                        "league": league,
                        "date": date,
                        "game": game_id,
                        "market": market,
                        "model": row.get("model") or "unknown",
                        "p_market": fields["clv_p_market"],
                        "clv": fields["clv_pp"],
                        "raw": row.get("raw_probability"),
                        "move": fields["price_move_pp"],
                        "clv_early": fields["clv_early_pp"],
                        "win": grades.get((league, date, row.get("home"), row.get("away"), market, selection,
                                           _pick_line(row.get("line"), market, selection))),
                    })
    return legs


def _mean(values):
    return sum(values) / len(values) if values else float("nan")


def _se(values):
    if len(values) < 2:
        return float("nan")
    centre = _mean(values)
    return (sum((v - centre) ** 2 for v in values) / (len(values) - 1) / len(values)) ** 0.5


def summarise(legs: list[dict], keys: tuple[str, ...], min_n: int, gate_pp: float) -> list[dict]:
    groups: dict[tuple, list[dict]] = defaultdict(list)
    for leg in legs:
        groups[tuple(leg[key] for key in keys)].append(leg)
    cells = []
    for cell, members in sorted(groups.items()):
        n = len(members)
        clv = [m["clv"] for m in members]
        mean, sd = _mean(clv), _se(clv) * math.sqrt(n)
        by_game: dict[str, list[float]] = defaultdict(list)
        for m in members:
            by_game[m["game"]].append(m["clv"])
        game_means = [_mean(v) for v in by_game.values()]
        games = len(game_means)
        se_clustered = _se(game_means) if games > 1 else float("nan")
        lower = mean - 2.0 * se_clustered
        settled = [(m["win"], m["p_market"]) for m in members if m["win"] is not None]
        realized = [100.0 * (win - p_market) for win, p_market in settled]
        raw = [100.0 * (m["raw"] - m["p_market"]) for m in members if m.get("raw") is not None]
        days = len({m["date"] for m in members})
        to_go = None
        if mean > gate_pp and sd > 0:  # legs for the lower bound to clear the gate, or the n floor
            legs_needed = max(0, max(min_n, math.ceil((2.0 * sd / (mean - gate_pp)) ** 2)) - n)
            to_go = (legs_needed, math.ceil(legs_needed / (n / days)) if legs_needed else 0)
        moves = [m["move"] for m in members if m.get("move") is not None]
        cells.append({
            "cell": " / ".join(cell),
            "n": n,
            "games": games,
            "mean": mean,
            "raw": _mean(raw),
            "shrink": mean - _mean(raw) if raw else float("nan"),
            "se_clustered": se_clustered,
            "lower": lower,
            "realized": _mean(realized),
            "n_realized": len(realized),
            "hit": _mean([100.0 * win for win, _ in settled]),
            "n_move": len(moves),
            "move": _mean(moves),
            "clv_early": _mean([m["clv_early"] for m in members if m.get("clv_early") is not None]),
            "toward": 100.0 * sum(1 for v in moves if v > 0) / len(moves) if moves else float("nan"),
            "to_go": to_go,
            "passes": n >= min_n and lower >= gate_pp and (not realized or _mean(realized) >= 0.0),
        })
    return cells


def _pp(value, width=8):
    return f"{value:>+{width}.2f}pp" if value == value else "-".rjust(width + 2)


def print_table(cells: list[dict]) -> None:
    print(f"{'cell':<46}{'n':>5}{'games':>7}{'CLV':>10}{'raw':>10}{'shrink':>9}{'SEcl':>7}{'LB':>10}"
          f"{'real':>10}{'hit':>7}{'to_go':>13}  gate")
    for c in cells:
        hit = f"{c['hit']:6.1f}%" if c["n_realized"] else "-"
        to_go = f"{c['to_go'][0]} legs/{c['to_go'][1]}d" if c["to_go"] else "-"
        print(f"{c['cell']:<46}{c['n']:>5}{c['games']:>7}{_pp(c['mean']):>10}{_pp(c['raw']):>10}"
              f"{_pp(c['shrink'], 6):>9}{c['se_clustered']:>7.2f}{_pp(c['lower']):>10}{_pp(c['realized']):>10}"
              f"{hit:>7}{to_go:>13}  {'PASS' if c['passes'] else '-'}")


def print_movement(cells: list[dict]) -> None:
    rows = [c for c in cells if c["n_move"]]
    if not rows:
        return
    print("\n== price movement: earliest quote -> frozen quote (same line) | move = implied at freeze minus "
          "at the earliest quote; positive = market moved toward the pick ==")
    print(f"{'cell':<46}{'n_move':>7}{'move':>10}{'toward':>8}{'CLV_early':>11}")
    for c in rows:
        toward = f"{c['toward']:6.0f}%" if c["toward"] == c["toward"] else "-"
        print(f"{c['cell']:<46}{c['n_move']:>7}{_pp(c['move']):>10}{toward:>8}{_pp(c['clv_early']):>11}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--localdata", default="localdata")
    parser.add_argument("--min-n", type=int, default=100, help="minimum n for the gate")
    parser.add_argument("--gate-pp", type=float, default=1.0, help="minimum lower bound, in points")
    args = parser.parse_args()
    legs = collect_legs(Path(args.localdata))
    if not legs:
        print("no priced two-sided full-game rows found")
        return
    dates = sorted({leg["date"] for leg in legs})
    settled = sum(1 for leg in legs if leg["win"] is not None)
    print(f"{len(legs)} priced full-game rows, {dates[0]} .. {dates[-1]}, "
          f"{len({(leg['league'], leg['game']) for leg in legs})} games, {settled} with a card grade, "
          f"{sum(1 for leg in legs if leg['move'] is not None)} with an earliest quote")
    rule = f"gate: n >= {args.min_n}, LB (mean - 2 x game-clustered SE) >= +{args.gate_pp}pp, realized >= 0"
    for keys in (("league", "market", "model"), ("league", "market")):
        cells = summarise(legs, keys, args.min_n, args.gate_pp)
        print(f"\n== {' x '.join(keys)} | {rule} ==")
        print_table(cells)
        if len(keys) == 2:
            print_movement(cells)
            passed = [c["cell"] for c in cells if c["passes"]]
    print(f"\nVERDICT: {len(passed)} league x market cell(s) pass the pre-registered gate"
          + (f": {', '.join(passed)}" if passed else ""))


if __name__ == "__main__":
    main()
