"""Per-cell closing-line (CLV) report over the committed pick lifecycle states.

For every league x market (x surface) cell over priced full-game rows: n,
mean CLV (model p minus devigged market p, in points), naive and
game-clustered standard error, the lower bound ``mean - 2 x clustered SE``,
and the pre-registered gate: ``n >= 100`` and lower bound ``>= +1pp``.

Reads the frozen ``clv_*`` fields; rows frozen before the fields existed are
re-derived with the same function. Stdlib only.

    python3 scripts/clv_gate_report.py [--localdata localdata] [--min-n 100] [--gate-pp 1.0]
"""

from __future__ import annotations

import argparse
import glob
import json
import sys
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from forecasting.clv import CLV_FIELDS, clv_shadow_fields  # noqa: E402


def collect_legs(localdata: Path) -> list[dict]:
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
                    legs.append({
                        "league": league,
                        "date": date,
                        "game": game_id,
                        "market": row.get("market"),
                        "model": row.get("model") or "unknown",
                        "clv": fields["clv_pp"],
                        "hold": fields["clv_overround_pp"],
                    })
    return legs


def summarise(legs: list[dict], keys: tuple[str, ...], min_n: int, gate_pp: float) -> list[dict]:
    groups: dict[tuple, list[dict]] = defaultdict(list)
    for leg in legs:
        groups[tuple(leg[key] for key in keys)].append(leg)
    cells = []
    for cell, members in sorted(groups.items()):
        n = len(members)
        mean = sum(m["clv"] for m in members) / n
        se = (sum((m["clv"] - mean) ** 2 for m in members) / (n - 1) / n) ** 0.5 if n > 1 else float("nan")
        by_game: dict[str, list[float]] = defaultdict(list)
        for m in members:
            by_game[m["game"]].append(m["clv"])
        game_means = [sum(v) / len(v) for v in by_game.values()]
        games = len(game_means)
        if games > 1:
            centre = sum(game_means) / games
            se_clustered = (sum((v - centre) ** 2 for v in game_means) / (games - 1) / games) ** 0.5
        else:
            se_clustered = float("nan")
        lower = mean - 2.0 * se_clustered
        cells.append({
            "cell": " / ".join(cell),
            "n": n,
            "games": games,
            "mean": mean,
            "se": se,
            "se_clustered": se_clustered,
            "lower": lower,
            "hold": sum(m["hold"] for m in members) / n,
            "passes": n >= min_n and lower >= gate_pp,
        })
    return cells


def print_table(cells: list[dict]) -> None:
    print(f"{'cell':<46}{'n':>5}{'games':>7}{'CLV':>9}{'SE':>7}{'SEcl':>7}{'LB':>9}{'hold':>8}  gate")
    for c in cells:
        print(f"{c['cell']:<46}{c['n']:>5}{c['games']:>7}{c['mean']:>+8.2f}pp{c['se']:>7.2f}"
              f"{c['se_clustered']:>7.2f}{c['lower']:>+8.2f}pp{c['hold']:>7.2f}pp  {'PASS' if c['passes'] else '-'}")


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
    print(f"{len(legs)} priced full-game rows, {dates[0]} .. {dates[-1]}, "
          f"{len({(leg['league'], leg['game']) for leg in legs})} games")
    rule = f"gate: n >= {args.min_n} and LB (mean - 2 x game-clustered SE) >= +{args.gate_pp}pp"
    for keys in (("league", "market", "model"), ("league", "market")):
        cells = summarise(legs, keys, args.min_n, args.gate_pp)
        print(f"\n== {' x '.join(keys)} | {rule} ==")
        print_table(cells)
    passed = [c["cell"] for c in summarise(legs, ("league", "market"), args.min_n, args.gate_pp) if c["passes"]]
    print(f"\nVERDICT: {len(passed)} league x market cell(s) pass the pre-registered gate"
          + (f": {', '.join(passed)}" if passed else ""))


if __name__ == "__main__":
    main()
