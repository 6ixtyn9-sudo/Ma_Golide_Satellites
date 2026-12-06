"""Bounded BetExplorer results-index sweep: reconciled finals history for the lanes
whose only gap is the corpus.

Why this exists
---------------
The three aggregator-match lanes (Greece, WCBA, WNBL -- ``AGGREGATOR_MATCH_LEAGUES``
in the pipeline) already settle from BetExplorer's match page: the split stated
beside the final is the reconciliation evidence. What they lack is *history*: the
fixtures lane only discovers forward fixtures, so each lane accumulates finals by
watching games go by, eight settled pages per run. This module turns the league's
own results index (one page, the same verified base path as the fixtures table,
``fixtures/`` -> ``results/``) into stored reconciled finals, a bounded number of
match pages per run.

Rules, in the order a row meets them
------------------------------------
- Identity is the 8-character match code in the URL -- the code the fixtures table
  and the settlement route already assign (store key ``betexplorer:<match_id>``).
  No name join anywhere. A row whose game is already in the store is never
  rewritten from scratch: a stored fixture is settled in place (``status`` and
  ``actual`` only), so its slug, evidence and tip time survive.
- The kickoff time comes from the match page, never the index row (rows are
  undated in practice). Preferred source: the page's JSON-LD ``SportsEvent``
  ``startDate`` with its ISO offset. Fallback: the page's single
  ``DD.MM.YYYY - HH:MM`` clock line read in the site's own zone (``SITE_TZ``,
  the same assumption the fixtures table already makes). Zero or several of
  either means the read is wrong, and the row is refused, never inferred.
- The result comes from ``parse_match_page`` (final plus the parenthesised split),
  which refuses a split that does not add up. The record is written with the
  settlement route's own attribution (``ActualResult.source``, overtime periods),
  so nothing downstream can tell a swept final from a settled one.
- Pacing: one match-page fetch per row, ``PACING_SECONDS`` apart (the repo's
  measured-safe value after the 2026-11-24 429). Every fetched page pays against
  the run's budget, whatever its disposition; a page with no readable kickoff is
  not cursor-marked and retries next run, and a streak of them aborts the run
  (``MAX_CONSECUTIVE_NO_START``) before the host is asked for the whole index.

Nothing here writes or decides: the pipeline's sweep arm does, under its own
write gate, and reports every refusal.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, replace
from datetime import datetime
from typing import Any, Callable, Dict, Optional, Tuple
from zoneinfo import ZoneInfo

from ..identity import to_utc_iso
from ..models import ActualResult, Game, GameStatus, League, PeriodKind
from .betexplorer import FIXTURES_URLS, SITE_TZ
from .betexplorer_fixtures import _season_label
from .betexplorer_results import (
    SOURCE,
    _text,
    match_page_url,
    parse_match_page,
)

PROVIDER = "betexplorer-sweep"

#: Seconds between match-page fetches: the host answered 429 to three pages a few
#: seconds apart on 2026-11-24, and the repo standardised 10 s for per-page reads.
PACING_SECONDS = 10.0

#: Consecutive pages with no readable kickoff after which a run stops: that many
#: in a row is a changed page, not a changed match, and the answer is to stop
#: asking, not to ask for the rest of the index.
MAX_CONSECUTIVE_NO_START = 3

#: Match-page answers that mean the page is gone for good: asking again is
#: pointless, so the row is cursor-marked and the rows behind it are swept. Every
#: other refusal the transport raises without retry (403, 451, request-level 4xx)
#: would hit each row alike -- a block or a changed contract, not a dead page --
#: so the run stops instead of retiring a season one row at a time.
GONE_PAGE_STATUSES = frozenset({404, 410})

_START_RE_FAIL = "match page states no JSON-LD SportsEvent startDate and no single clock line"
_START_RE_MANY = "match page states more than one SportsEvent startDate or clock line"

_SPORTS_EVENT_RE = re.compile(r'"@type"\s*:\s*"SportsEvent"')
_START_DATE_RE = re.compile(r'"startDate"\s*:\s*"([^"]+)"')
#: ``24.11.2026 - 12:00`` -- the line the settlement reader captured verbatim on
#: 2026-11-25, in the site's own wall clock.
_CLOCK_LINE_RE = re.compile(r"\b(\d{1,2})\.(\d{2})\.(\d{4})\s+-\s+(\d{1,2}):(\d{2})\b")


def results_index_url(league: League) -> str:
    """The league's results index, rebuilt from its verified fixtures path.

    Refuses to invent a path: the league must already be registered in
    ``FIXTURES_URLS`` with a ``fixtures/``-shaped base (the guard
    ``match_page_url`` applies to match pages).
    """

    base = FIXTURES_URLS.get(league.value)
    if base is None:
        raise ValueError(f"{league.value!r} has no verified fixtures path")
    if not base.endswith("fixtures/"):
        raise ValueError(f"unexpected fixtures path for {league}: {base}")
    return base[: -len("fixtures/")] + "results/"


def parse_match_start(html: str) -> Tuple[datetime, str]:
    """The kickoff time and its basis: ``("json_ld_start_date" | "site_clock_line")``.

    Exactly one SportsEvent with exactly one ISO ``startDate`` wins. With no
    JSON-LD at all, exactly one ``DD.MM.YYYY - HH:MM`` line in ``SITE_TZ`` is
    accepted. Anything else -- none, several, a naive timestamp -- raises
    ``ValueError``: a wrong date moves the model's "result available before tip"
    cutoff, so it is never inferred.
    """

    body = html or ""
    events = _SPORTS_EVENT_RE.findall(body)
    starts = _START_DATE_RE.findall(body)
    if events or starts:
        if len(events) != 1 or len(starts) != 1:
            raise ValueError(_START_RE_MANY)
        try:
            parsed = datetime.fromisoformat(starts[0].replace("Z", "+00:00"))
        except ValueError as exc:
            raise ValueError(f"unparseable SportsEvent startDate: {starts[0]!r}") from exc
        if parsed.tzinfo is None:
            raise ValueError(f"SportsEvent startDate carries no offset: {starts[0]!r}")
        return parsed, "json_ld_start_date"
    clocks = _CLOCK_LINE_RE.findall(_text(body))
    if len(clocks) != 1:
        raise ValueError(_START_RE_MANY if len(clocks) > 1 else _START_RE_FAIL)
    day, month, year, hour, minute = (int(part) for part in clocks[0])
    return datetime(year, month, day, hour, minute, tzinfo=ZoneInfo(SITE_TZ)), "site_clock_line"


@dataclass(frozen=True)
class SweepOutcome:
    """One row's disposition: ``written`` (carries the game), ``no_split``, ``no_start``."""

    match_id: str
    status: str
    detail: str = ""
    game: Optional[Game] = None


def sweep_row(
    league: League,
    match_id: str,
    slug: str,
    home_name: str,
    away_name: str,
    fetch: Callable[[str], str],
    stored: Optional[Game] = None,
) -> SweepOutcome:
    """Turn one results-index row into a reconciled final, or refuse it.

    ``stored`` is the store's record for the same code when one exists: a stored
    fixture is settled in place exactly as the settlement route does, so nothing
    the fixtures lane recorded is lost. Refusals are typed, never guesses.
    """

    url = match_page_url(league.value, slug, match_id)
    html = fetch(url)
    try:
        start, basis = parse_match_start(html)
    except ValueError as exc:
        return SweepOutcome(match_id, "no_start", str(exc))
    periods = parse_match_page(html)
    if periods is None:
        return SweepOutcome(match_id, "no_split", f"{url}: no reconcilable split")
    actual = ActualResult(
        period_kind=PeriodKind.QUARTERS,
        home_quarters=list(periods.home_quarters),
        away_quarters=list(periods.away_quarters),
        home_overtime=periods.home_overtime,
        away_overtime=periods.away_overtime,
        home_final=float(periods.home_final),
        away_final=float(periods.away_final),
        overtime_periods=len(periods.overtime),
        source=SOURCE,
    )
    ok, reason = actual.reconciles()
    if not ok:
        return SweepOutcome(match_id, "no_split", f"betexplorer:{match_id}: rejected split ({reason})")
    if stored is not None:
        evidence = dict(stored.evidence or {})
        evidence["history"] = "betexplorer results index sweep"
        game = replace(stored, status=GameStatus.FINAL, actual=actual, evidence=evidence)
    else:
        evidence: Dict[str, Any] = {
            "identity": "provider match code from the results row href",
            "name_join": "not used",
            "source_permission": "unresolved",
            "history": "betexplorer results index sweep",
            "kickoff_basis": basis,
        }
        if basis == "site_clock_line":
            evidence["tip_timezone_assumed"] = SITE_TZ
        game = Game(
            game_id=f"betexplorer:{match_id}",
            league=league,
            season=_season_label(start.astimezone(ZoneInfo(SITE_TZ))),
            home_team_id="",
            away_team_id="",
            home_name=home_name,
            away_name=away_name,
            scheduled_utc=to_utc_iso(start),
            status=GameStatus.FINAL,
            provider_ids={"betexplorer": match_id, "betexplorer_slug": slug},
            actual=actual,
            evidence=evidence,
        )
    return SweepOutcome(match_id, "written", "", game)


def settled_final(game: Optional[Game]) -> bool:
    """Whether a stored record already is a reconciled final (nothing left to sweep)."""

    return (
        game is not None
        and game.status is GameStatus.FINAL
        and game.actual is not None
        and game.actual.reconciles()[0]
    )


__all__ = [
    "GONE_PAGE_STATUSES",
    "MAX_CONSECUTIVE_NO_START",
    "PACING_SECONDS",
    "PROVIDER",
    "SweepOutcome",
    "parse_match_start",
    "results_index_url",
    "settled_final",
    "sweep_row",
]
