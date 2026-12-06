"""Per-cell closing-line (CLV) report over the committed pick lifecycle states.

For every league x market (x surface) cell over priced full-game rows:

  CLV    model p minus devigged market p at freeze, in points, with a
         game-clustered standard error (SEcl) and the lower bound mean - 2 x SEcl
  real   outcome minus devigged market p, joined from the settled pick cards
  to_go  legs still needed for the lower bound to reach the gate at the current
         mean and spread, and the days that takes at the cell's observed rate
  gate   PASS iff n >= --min-n, lower bound >= --gate-pp, and (where grades
         exist) the realized residual is not negative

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
_GRADE = re.compile(r"grade=(✅ WIN|❌ LOSS)\s+·")


def _pick_line(line, market: str, selection: str):
    """The card renders spreads pick-referenced (mirrored for away) and totals as the threshold."""
    if line is None:
        return None
    return -float(line) if market == "spread" and selection == "away" else float(line)


def card_grades(localdata: Path) -> dict[tuple, float]:
    """(league, home, away, market, selection, pick_line) -> 1/0 from settled full-game card lines.

    Repeat cards of one pick must agree; otherwise the pick is dropped.
    """
    seen: dict[tuple, set[float]] = defaultdict(set)
    for path in glob.glob(str(localdata / "*" / "picks_*.txt")):
        league = Path(path).parent.name
        game = pick = None
        for text in Path(path).read_text(encoding="utf-8").splitlines():
            header = _HEADER.match(text)
            if header:
                game = (league, header.group(1).strip(), header.group(2).strip())
                continue
            found = _PICK.match(text)
            if found and game:
                line = float(found.group(2)) if found.group(2) else None
                pick = game + (found.group(1).lower(), found.group(3).lower(), line)
                continue
            grade = _GRADE.search(text)
            if grade and pick:
                seen[pick].add(1.0 if grade.group(1) == "✅ WIN" else 0.0)
                pick = None
    return {key: next(iter(values)) for key, values in seen.items() if len(values) == 1}


def collect_legs(localdata: Path) -> list[dict]:
    grades = card_grades(localdata)
    legs = []
    for path in sorted(glob.glob(str(localdata / "*" / "pick_lifecycle_state.json"))):
        league = Path(path).parent.name
        state = json.loads(Path(path).read_text())
        for date, games in (state.get("frozen_by_date") or {}).items():
            for game_id, game in games.items():
                for row in game.get("rows") or []:
                    if row.get("period") != "full_game":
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
                        "win": grades.get((league, row.get("home"), row.get("away"), market, selection,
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
        settled = [m["win"] for m in members if m["win"] is not None]
        realized = [100.0 * (win - m["p_market"]) for win, m in zip(settled, [x for x in members if x["win"] is not None])]
        days = len({m["date"] for m in members})
        to_go = None
        if mean > gate_pp and sd > 0:  # legs for the lower bound to clear the gate, or the n floor
            legs_needed = max(0, max(min_n, math.ceil((2.0 * sd / (mean - gate_pp)) ** 2)) - n)
            to_go = (legs_needed, math.ceil(legs_needed / (n / days)) if legs_needed else 0)
        cells.append({
            "cell": " / ".join(cell),
            "n": n,
            "games": games,
            "mean": mean,
            "se_clustered": se_clustered,
            "lower": lower,
            "realized": _mean(realized),
            "n_realized": len(realized),
            "hit": _mean([100.0 * win for win in settled]),
            "to_go": to_go,
            "passes": n >= min_n and lower >= gate_pp and (not realized or _mean(realized) >= 0.0),
        })
    return cells


def print_table(cells: list[dict]) -> None:
    print(f"{'cell':<46}{'n':>5}{'games':>7}{'CLV':>9}{'SEcl':>7}{'LB':>9}{'real':>9}{'hit':>7}{'to_go':>13}  gate")
    for c in cells:
        real = f"{c['realized']:+8.2f}pp" if c["n_realized"] else "-"
        hit = f"{c['hit']:6.1f}%" if c["n_realized"] else "-"
        to_go = f"{c['to_go'][0]} legs/{c['to_go'][1]}d" if c["to_go"] else "-"
        print(f"{c['cell']:<46}{c['n']:>5}{c['games']:>7}{c['mean']:>+8.2f}pp{c['se_clustered']:>7.2f}"
              f"{c['lower']:>+8.2f}pp{real:>9}{hit:>7}{to_go:>13}  {'PASS' if c['passes'] else '-'}")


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
          f"{len({(leg['league'], leg['game']) for leg in legs})} games, {settled} with a card grade")
    rule = f"gate: n >= {args.min_n}, LB (mean - 2 x game-clustered SE) >= +{args.gate_pp}pp, realized >= 0"
    for keys in (("league", "market", "model"), ("league", "market")):
        print(f"\n== {' x '.join(keys)} | {rule} ==")
        print_table(summarise(legs, keys, args.min_n, args.gate_pp))
    passed = [c["cell"] for c in summarise(legs, ("league", "market"), args.min_n, args.gate_pp) if c["passes"]]
    print(f"\nVERDICT: {len(passed)} league x market cell(s) pass the pre-registered gate"
          + (f": {', '.join(passed)}" if passed else ""))


if __name__ == "__main__":
    main()
