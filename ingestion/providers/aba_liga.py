"""ABA League schedule/result adapter for an externally referenced route contract.

Contract reference
------------------
This adapter targets the league's own server-rendered PHP pages. Its route and
markup contract is referenced from SportsDataverse documentation describing
third-party captures from ``www.aba-liga.com`` on 2026-10-12
(``sportsdataverse-py`` commit ``2fdd061``); Ma Golide retains no first-party
source response in this repository:

* ``/calendar/{sez}/1/`` is a complete ABA League season calendar. ``sez`` is
  the season start year minus 2000 (25 means 2025-26); game numbers restart
  every season.
* ``/match/{game_no}/{sez}/1/Overview`` carries stable team IDs, final score,
  Q1--Q4 and any OT periods for completed games. While an event is live, that
  request can resolve to a ``/match-live/{game_no}/{sez}/1/`` view: its
  image-only header team links carry scoped IDs in official left-to-right
  home/away order, while its explicitly labelled ``#home_stats_live`` and
  ``#guest_stats_live`` links carry the display names. A current calendar can
  itself expose the same numeric event identity through ``/match-live``.
* The external reference reports that the site labels wall-clock times ``CET``
  even during daylight saving. The parser treats those values as
  ``Europe/Belgrade`` wall-clock time, never as a fixed UTC offset; this remains
  subject to first-party capture confirmation.

The source's automation/reuse terms remain unresolved, as they are for several
existing public schedule adapters. That fact remains explicit in provenance and
does not create a price, ticket, ROI, or execution entitlement. The adapter's
injected-text seam is for hermetic tests; live use reads the public official
pages. Every scope, identity, period, and final reconciliation check below
fails closed rather than guessing from a score or table order.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from html.parser import HTMLParser
import hashlib
import re
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence
from zoneinfo import ZoneInfo

from ..http import HttpClient
from ..identity import canonical_team_name, normalize_team_name, parse_utc, to_utc_iso
from ..models import ActualResult, CoverageGap, CoverageState, Game, GameStatus, League, PeriodKind
from . import IdentityError

PROVIDER = "aba_liga"
LEAGUE = League.ABA_LEAGUE
HOST = "https://www.aba-liga.com"
SITE_TZ = "Europe/Belgrade"
LEAGUE_ID = 1
FIRST_SEASON_END_YEAR = 2002
# These seasons are explicitly outside the historical-completeness target.
# Their known row variants lack a verified canonical parser contract, so the
# pipeline records visible policy exclusions rather than fabricating rows or
# silently stepping around them. Other problematic historical variants are
# deliberately NOT covered by this exclusion.
HISTORY_EXCLUDED_SEASONS = {
    2009: "operator policy excludes 2008-09 pending a verified legacy calendar contract",
    2020: (
        "operator policy excludes 2019-20: the COVID-cancelled season retains "
        "an official unregistered awarded-score row without reconcilable periods"
    ),
}
EVIDENCE = (
    "ROUTE_CONTRACT_REFERENCED (external SportsDataverse documentation describes "
    "2026-10-12 captures; no Ma Golide first-party capture retained; tests are "
    "synthetic; source terms unreviewed)"
)

TextFetch = Callable[[str], str]

_LAST_GAPS: List[CoverageGap] = []
_LAST_REJECTED_PAGE_DIAGNOSTICS: Optional[Dict[str, Any]] = None
_LAST_ADMINISTRATIVE_DISPOSITIONS: List["AdministrativeDisposition"] = []
_LAST_HISTORY_PROGRESS_GAME_NO = 0


@dataclass(frozen=True)
class AdministrativeDisposition:
    """A league-recorded administrative outcome, never a played-game final.

    ABA's official archive can register a FIBA-default 20:0/0:20 result for a
    forfeit, withdrawal, disqualification, or a played game later annulled.
    This compact record is event-scoped, contains no team-name exception, and
    must not be persisted as a ``Game`` or used in result/model/ROI history.
    """

    season_end_year: int
    game_no: int
    game_id: str
    calendar_score: tuple[int, int]
    disposition_kind: str
    calendar_has_exact_tip: bool


@dataclass
class _Node:
    tag: str
    attrs: Dict[str, str]
    parent: Optional["_Node"] = None
    children: List[object] = field(default_factory=list)

    def classes(self) -> set[str]:
        return set(self.attrs.get("class", "").split())

    def text(self) -> str:
        chunks: List[str] = []
        stack = list(reversed(self.children))
        while stack:
            item = stack.pop()
            if isinstance(item, _Node):
                stack.extend(reversed(item.children))
            else:
                chunks.append(str(item))
        return re.sub(r"\s+", " ", "".join(chunks)).strip()

    def descendants(self) -> Iterable["_Node"]:
        stack = list(reversed(self.children))
        while stack:
            item = stack.pop()
            if isinstance(item, _Node):
                yield item
                stack.extend(reversed(item.children))

    def find_all(
        self, *, tag: Optional[str] = None, class_name: Optional[str] = None, ident: Optional[str] = None
    ) -> List["_Node"]:
        return [
            node
            for node in self.descendants()
            if (tag is None or node.tag == tag)
            and (class_name is None or class_name in node.classes())
            and (ident is None or node.attrs.get("id") == ident)
        ]

    def find(
        self, *, tag: Optional[str] = None, class_name: Optional[str] = None, ident: Optional[str] = None
    ) -> Optional["_Node"]:
        rows = self.find_all(tag=tag, class_name=class_name, ident=ident)
        return rows[0] if rows else None

    def direct(self, *tags: str) -> List["_Node"]:
        return [
            item
            for item in self.children
            if isinstance(item, _Node) and (not tags or item.tag in tags)
        ]


class _Tree(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.root = self.current = _Node("root", {})

    def handle_starttag(self, tag: str, attrs) -> None:  # type: ignore[no-untyped-def]
        node = _Node(tag, {str(key): str(value or "") for key, value in attrs}, self.current)
        self.current.children.append(node)
        if tag not in {"area", "base", "br", "col", "img", "input", "link", "meta", "source"}:
            self.current = node

    def handle_startendtag(self, tag: str, attrs) -> None:  # type: ignore[no-untyped-def]
        self.current.children.append(_Node(tag, {str(key): str(value or "") for key, value in attrs}, self.current))

    def handle_endtag(self, tag: str) -> None:
        node: Optional[_Node] = self.current
        while node is not None and node.tag != tag:
            node = node.parent
        if node is not None and node.parent is not None:
            self.current = node.parent

    def handle_data(self, data: str) -> None:
        self.current.children.append(data)


def _dom(html: str) -> _Node:
    if not isinstance(html, str) or not html.strip():
        raise IdentityError(f"{PROVIDER}: empty or non-text HTML response")
    parser = _Tree()
    parser.feed(html)
    parser.close()
    return parser.root


def is_enabled() -> bool:
    """The canonical schedule/result adapter is enabled for ABA League."""

    return True


def last_quota() -> Dict[str, object]:
    return {}


def last_gaps() -> List[CoverageGap]:
    return list(_LAST_GAPS)


def last_administrative_dispositions() -> List[AdministrativeDisposition]:
    """Administrative rows classified during the latest adapter operation."""

    return list(_LAST_ADMINISTRATIVE_DISPOSITIONS)


def last_history_progress_game_no() -> int:
    """Highest ordered terminal history row resolved by the latest batch."""

    return _LAST_HISTORY_PROGRESS_GAME_NO


def _reset_gaps() -> None:
    global _LAST_HISTORY_PROGRESS_GAME_NO, _LAST_REJECTED_PAGE_DIAGNOSTICS
    _LAST_GAPS.clear()
    _LAST_ADMINISTRATIVE_DISPOSITIONS.clear()
    _LAST_HISTORY_PROGRESS_GAME_NO = 0
    _LAST_REJECTED_PAGE_DIAGNOSTICS = None


def last_rejected_page_diagnostics() -> Optional[Dict[str, Any]]:
    """Bounded structural facts about the most recently rejected detail page.

    Derived only from the already-fetched response and replaced on each new
    rejection. Purely evidential: it never influences whether a page is
    accepted, and normal parsing neither requires nor produces it.
    """

    return dict(_LAST_REJECTED_PAGE_DIAGNOSTICS) if _LAST_REJECTED_PAGE_DIAGNOSTICS else None


_TEAM_LINK_RE = re.compile(r"^/team/\d+/\d+/\d+(?:/\d+)?/[a-z0-9_-]*/?$")


def _rejected_page_diagnostics(
    root: _Node,
    html: str,
    season: int,
    game_no: int,
    reason: str,
) -> Dict[str, Any]:
    """Collect a bounded, allowlisted description of a rejected detail page.

    Modeled on bounded structural-diagnostics practice: only facts needed to
    distinguish an official layout change from a genuine identity
    contradiction are retained — scope numbers, a response hash, candidate
    scoped team-anchor paths and their canonical labels, and the anchored
    header shape. No HTML, cookies, headers, arbitrary page text or values
    from unrelated page regions are captured, and nothing here can make a
    page accepted.
    """

    block = root.find(tag="div", ident="match_clubs_and_results_info_table")
    cells = _header_row_cells(root)
    slots = _flanking_club_slots(cells)
    anchor_paths: List[str] = []
    labels: List[str] = []
    if block is not None:
        for cell in block.find_all(tag="td", class_name="hidden-xs"):
            club = cell.find(tag="span", class_name="club")
            anchor = club.find(tag="a") if club else None
            if anchor is None:
                continue
            href = anchor.attrs.get("href", "")
            path = href.split("?", 1)[0].split("#", 1)[0]
            if _TEAM_LINK_RE.fullmatch(path) and path not in anchor_paths and len(anchor_paths) < 8:
                anchor_paths.append(path)
            label = canonical_team_name(anchor.text())[:120]
            if label and label not in labels and len(labels) < 8:
                labels.append(label)
    return {
        "game_no": game_no,
        "season_end_year": season,
        "season_key": season_key(season),
        "league_id": LEAGUE_ID,
        "response_sha256": hashlib.sha256(html.encode("utf-8")).hexdigest(),
        "header_block_present": block is not None,
        "header_row_cells": len(cells),
        "score_flanked_shape_present": slots is not None,
        "candidate_team_anchor_paths": anchor_paths,
        "candidate_canonical_team_labels": labels,
        "reason": reason[:200],
        "notice": (
            "Bounded structural evidence from the fetched response; not an "
            "identity, orientation or settlement assertion."
        ),
    }


def _reject_identity(
    exc: IdentityError,
    root: _Node,
    html: str,
    season: int,
    game_no: int,
) -> IdentityError:
    """Attach bounded diagnostics to an identity rejection and remember it."""

    global _LAST_REJECTED_PAGE_DIAGNOSTICS
    diagnostics = _rejected_page_diagnostics(root, html, season, game_no, str(exc))
    _LAST_REJECTED_PAGE_DIAGNOSTICS = diagnostics
    exc.diagnostics = diagnostics  # type: ignore[attr-defined]
    return exc


def _gap(game_id: Optional[str], field: str, detail: str, *, reason: CoverageState = CoverageState.MISSING) -> None:
    _LAST_GAPS.append(
        CoverageGap(
            game_id=game_id,
            required_field=field,
            reason=reason,
            provider=PROVIDER,
            detail=detail[:200],
        )
    )


def _text_fetch(text_fetch: Optional[TextFetch]) -> TextFetch:
    """Use injected fixture text when supplied, otherwise the official page."""

    return text_fetch or HttpClient().get_text


def season_end_year(day: date) -> int:
    """ABA season end year for a league-local date (season starts in autumn)."""
    return day.year + 1 if day.month >= 8 else day.year


def season_key(season: int) -> int:
    if isinstance(season, bool) or not isinstance(season, int):
        raise ValueError("ABA season end year must be an integer")
    if season < FIRST_SEASON_END_YEAR:
        raise ValueError(f"ABA historical floor is {FIRST_SEASON_END_YEAR}")
    return season - 2001


def calendar_url(season: int) -> str:
    return f"{HOST}/calendar/{season_key(season)}/{LEAGUE_ID}/"


def match_url(game_no: int, season: int) -> str:
    if isinstance(game_no, bool) or not isinstance(game_no, int) or game_no < 1:
        raise ValueError("ABA game number must be a positive integer")
    return f"{HOST}/match/{game_no}/{season_key(season)}/{LEAGUE_ID}/Overview"


def _hidden(root: _Node, ident: str) -> Optional[str]:
    node = root.find(tag="input", ident=ident)
    return node.attrs.get("value") if node else None


def _int(value: Optional[str], label: str) -> int:
    if value is None or not re.fullmatch(r"\d+", value.strip()):
        raise IdentityError(f"{PROVIDER}: {label} is missing or non-numeric")
    return int(value)


def _season_label(season: int) -> str:
    return f"{season - 1}-{season % 100:02d}"


def _game_ref(season: int, game_no: int) -> str:
    return f"{PROVIDER}:{season_key(season)}:{LEAGUE_ID}:{game_no}"


def _provider_event_id(season: int, game_no: int) -> str:
    return f"{season_key(season)}:{LEAGUE_ID}:{game_no}"


def _pair(anchor: _Node, label: str) -> tuple[str, str]:
    span = next((item for item in anchor.direct("span") if item.text() == ":"), None)
    if span is None:
        raise IdentityError(f"{PROVIDER}: {label} has no explicit home/away separator")
    index = anchor.children.index(span)

    def text(items: Sequence[object]) -> str:
        output: List[str] = []
        for item in items:
            output.append(item.text() if isinstance(item, _Node) else str(item))
        return re.sub(r"\s+", " ", "".join(output)).strip()

    home, away = text(anchor.children[:index]), text(anchor.children[index + 1 :])
    if not home or not away:
        raise IdentityError(f"{PROVIDER}: {label} has an unresolved team")
    return home, away


def _parse_when(value: str, label: str) -> str:
    text = re.sub(r"\s+", " ", value or "").strip()
    match = re.fullmatch(
        r"(?:[A-Za-z]+, )?(\d{2})\.(\d{2})\.(\d{4}) (\d{2}):(\d{2}) "
        r"(?:CET|CEST|Local time)(?: \([^()]+\))?",
        text,
    )
    if match is None:
        raise IdentityError(
            f"{PROVIDER}: {label} has no readable CET/CEST/Local time timestamp: {text!r}"
        )
    try:
        local = datetime(
            int(match.group(3)),
            int(match.group(2)),
            int(match.group(1)),
            int(match.group(4)),
            int(match.group(5)),
            tzinfo=ZoneInfo(SITE_TZ),
        )
    except ValueError as exc:
        raise IdentityError(f"{PROVIDER}: {label} has invalid timestamp {text!r}") from exc
    return to_utc_iso(local)


def _is_unpinned_date_range(value: str) -> bool:
    """Recognize an upcoming calendar placeholder with no canonical tip time."""

    text = re.sub(r"\s+", " ", value or "").strip()
    return bool(
        re.fullmatch(
            r"(?:[A-Za-z]+, )?\d{2}\.\d{2}\.\d{4}\s*-\s*"
            r"(?:[A-Za-z]+, )?\d{2}\.\d{2}\.\d{4}",
            text,
        )
    )


def _is_unpinned_date(value: str) -> bool:
    """Recognize a future calendar row that has a day but no exact tip time."""

    text = re.sub(r"\s+", " ", value or "").strip()
    return bool(re.fullmatch(r"(?:[A-Za-z]+, )?\d{2}\.\d{2}\.\d{4}", text))


def _is_announced_later(value: str) -> bool:
    """Recognize the official page's ``TBA``/``TBD`` in place of a tip time.

    The calendar publishes a literal ``TBA`` for a round whose tip times are
    not fixed yet. That is the same statement as a date range -- the source has
    not selected a tip -- so it cannot pin a canonical fixture either. Read as
    text it is an unreadable timestamp, and run 48993313051 (2026-12-12T15:47Z)
    exited 1 on exactly that row: one announced-later game took the whole lane
    down, settlement included. It is skipped as visible coverage telemetry, and
    a *scored* row carrying it still fails closed.
    """

    text = re.sub(r"\s+", " ", value or "").strip()
    return bool(re.fullmatch(r"(?:tba|tbd)\.?", text, re.IGNORECASE))


def _scope_calendar(root: _Node, season: int) -> None:
    selected = root.find(tag="select", ident="season")
    if selected is None:
        raise IdentityError(f"{PROVIDER}: calendar has no selected-season control")
    expected = f"{season_key(season)}/{LEAGUE_ID}/"
    options = selected.find_all(tag="option")
    chosen = next((option.attrs.get("value") for option in options if "selected" in option.attrs), None)
    if chosen != expected:
        raise IdentityError(f"{PROVIDER}: calendar scope {chosen!r} does not match {expected!r}")


@dataclass(frozen=True)
class CalendarGame:
    game_no: int
    season: int
    home_name: str
    away_name: str
    # Administrative awards can be on the official calendar after a fixture
    # was cancelled and no canonical tip remains. They are never Game records.
    scheduled_utc: Optional[str]
    phase: str
    score: Optional[tuple[int, int]]

    @property
    def has_final(self) -> bool:
        """Whether the calendar carries a terminal score-shaped result."""

        return self.score is not None


def _is_default_forfeit_score(score: Optional[tuple[int, int]]) -> bool:
    """Recognise FIBA's score convention without treating it as a game final."""

    return score in {(20, 0), (0, 20)}


def _is_full_matchup_presentation(anchor: _Node, cell: _Node) -> bool:
    """Whether this anchor is the event cell's authoritative full-name line.

    The official calendar renders one event cell as two same-route anchors: a
    compact ``p.visible-xs`` club-code line for small viewports and the
    full-name ``p.hidden-xs`` matchup line that the detail page's header
    mirrors. Viewport codes are presentation abbreviations, not club
    identities, so the calendar-to-detail identity comparison must read the
    full-name line.
    """

    node = anchor.parent
    while node is not None and node is not cell:
        if node.tag == "p" and "hidden-xs" in node.classes():
            return True
        node = node.parent
    return False


def _calendar_match_ref(cell: _Node) -> Optional[tuple[_Node, int, int, int]]:
    """Return the sole official match route exposed by a calendar event cell.

    The historic calendar contract put this link in ``p.hidden-xs``.  Current
    fixtures may use a ``match-live`` route with the same numeric identity.
    The route itself is the identity authority, not that presentation wrapper,
    so accept either route form when relocated within the same event cell.
    Multiple route-shaped
    anchors to distinct routes remain ambiguous and fail closed.  Responsive
    markup may repeat a link to the *same* route; those are presentation
    duplicates, not competing event identities.  Among same-route duplicates
    the full-name ``p.hidden-xs`` matchup line takes precedence: the compact
    ``p.visible-xs`` club-code twin would otherwise supply viewport codes as
    the calendar's home/away names and contradict the detail header.
    """

    matches: List[tuple[_Node, int, int, int]] = []
    for anchor in cell.find_all(tag="a"):
        href = anchor.attrs.get("href", "")
        match = re.search(r"/match(?:-live)?/(\d+)/(\d+)/(\d+)/Overview", href)
        if match is not None:
            game_no, season_key_value, league_id = (int(value) for value in match.groups())
            matches.append((anchor, game_no, season_key_value, league_id))
    matchup_matches = [
        candidate
        for candidate in matches
        if any(span.text() == ":" for span in candidate[0].direct("span"))
    ]
    # A link that is not itself the displayed home/away matchup cannot supply
    # this row's identity.  Responsive/icon/related links are therefore not
    # competing event identities when the cell contains one explicit matchup.
    candidates = matchup_matches or matches
    identities = {
        (game_no, season_key_value, league_id)
        for _, game_no, season_key_value, league_id in candidates
    }
    if len(identities) > 1:
        raise IdentityError(f"{PROVIDER}: calendar row has ambiguous scoped match links")
    full_name_candidates = [
        candidate
        for candidate in candidates
        if _is_full_matchup_presentation(candidate[0], cell)
    ]
    preferred = full_name_candidates or candidates
    return preferred[0] if preferred else None


def _unlinked_calendar_row_signal(cells: Sequence[_Node]) -> Optional[str]:
    """Classify identity-relevant content in an unlinked calendar row.

    The calendar header defines columns 2 and 3 as Result and Date and Time;
    score/time-looking descendant text elsewhere in the matchup or Info cells
    is not an authoritative result or tip for this unlinked row.  A one-cell
    row has no reliable columns, so any score/date/time signal in it remains a
    fail-closed malformed-fixture signal.
    """

    if len(cells) == 1:
        text = cells[0].text()
        if re.search(
            r"\d+\s*:\s*\d+|\d{2}\.\d{2}\.\d{4}|\b(?:CET|CEST|Local time)\b",
            text,
        ):
            return "malformed"
        return None
    result = cells[1].text() if len(cells) > 1 else ""
    when = cells[2].text() if len(cells) > 2 else ""
    if re.search(r"\d+\s*:\s*\d+", result):
        return "scored"
    if re.search(r"\b\d{1,2}:\d{2}\b", when):
        return "timed"
    return None


def parse_calendar(html: str, season: int) -> List[CalendarGame]:
    """Parse a scoped official season calendar without inventing identities."""
    root = _dom(html)
    _scope_calendar(root, season)
    games: List[CalendarGame] = []
    game_numbers: List[int] = []
    unpinned_rows = 0
    expected = (season_key(season), LEAGUE_ID)
    for table in root.find_all(tag="table", class_name="league_calendar_table"):
        panel = table.parent
        while panel is not None and "panel" not in panel.classes():
            panel = panel.parent
        title = panel.find(tag="h4", class_name="panel-title") if panel else None
        # Bootstrap's accordion toggle appends a private-use icon glyph to the
        # otherwise user-facing round label. It is presentation, not phase ID.
        phase = re.sub(r"[\ue000-\uf8ff]", "", title.text()).strip() if title else "League"
        header = table.find(tag="thead")
        body = table.find(tag="tbody")
        header_row = header.find(tag="tr") if header else None
        if header_row is None or body is None:
            raise IdentityError(f"{PROVIDER}: calendar table has no header/body")
        labels = [cell.text() for cell in header_row.direct("th", "td")]
        if labels not in (["Game", "Result", "Date and Time", "Info"], ["Game", "Result", "Date and Time", "Info", "Group"]):
            raise IdentityError(f"{PROVIDER}: calendar header drift {labels!r}")
        for row in body.direct("tr"):
            cells = row.direct("td", "th")
            # Some future bracket slots are rendered as one unscored matchup
            # cell instead of the normal result/time columns. They have no
            # canonical tip and must be visible coverage telemetry, never an
            # invented fixture. Any score or timestamp-shaped content keeps
            # failing closed: it cannot be a harmless placeholder.
            undated_placeholder = len(cells) == 1
            if len(cells) != len(labels) and not undated_placeholder:
                raise IdentityError(f"{PROVIDER}: calendar row width {len(cells)} != {len(labels)}")
            match_ref = _calendar_match_ref(cells[0])
            if match_ref is None:
                signal = _unlinked_calendar_row_signal(cells)
                if signal is not None:
                    # Do not retain the row's displayed values in diagnostics:
                    # a caller needs its structural class to investigate the
                    # official page, not an unpinned source-derived identity.
                    raise IdentityError(
                        f"{PROVIDER}: calendar has an unlinked scored or timed row "
                        f"(classification={signal}; cell_count={len(cells)}; "
                        "authoritative_columns=result,date-and-time)"
                    )
                # A row with no match route cannot establish a canonical event
                # identity.  It is only safe to treat as an unpinned
                # non-event/placeholder after excluding scores and exact times;
                # record the omission visibly without retaining source text.
                _gap(
                    None,
                    "official_schedule_identity",
                    "calendar contains an unlinked, unscored, untimed row; "
                    "no canonical game emitted",
                    reason=CoverageState.NOT_APPLICABLE,
                )
                continue
            anchor, game_no, sez, lea = match_ref
            if (sez, lea) != expected:
                raise IdentityError(f"{PROVIDER}: calendar link {sez}/{lea} is outside requested scope")
            game_numbers.append(game_no)
            if undated_placeholder:
                lone_text = cells[0].text()
                if re.search(r"\d+\s*:\s*\d+|\d{2}\.\d{2}\.\d{4}|\b(?:CET|CEST)\b", lone_text):
                    raise IdentityError(
                        f"{PROVIDER}: calendar game {game_no} has an incomplete scored or timed row"
                    )
                unpinned_rows += 1
                _gap(
                    _game_ref(season, game_no),
                    "official_schedule_time",
                    f"calendar game {game_no} has an unscored undated placeholder; "
                    "no canonical game emitted",
                    reason=CoverageState.NOT_APPLICABLE,
                )
                continue
            result = cells[1].text()
            score_match = re.fullmatch(r"(\d+)\s*:\s*(\d+)", result)
            if score_match is None and result:
                raise IdentityError(f"{PROVIDER}: calendar result is malformed: {result!r}")
            score = (
                (int(score_match.group(1)), int(score_match.group(2)))
                if score_match is not None
                else None
            )
            when = cells[2].text()
            unpinned_kind = None
            if not when:
                unpinned_kind = "missing date and time"
            elif _is_unpinned_date_range(when):
                unpinned_kind = "date range"
            elif _is_unpinned_date(when):
                unpinned_kind = "date"
            elif _is_announced_later(when):
                unpinned_kind = "announced-later placeholder"
            if unpinned_kind is not None:
                # A scored but unpinned row stays a hard failure unless it
                # uses FIBA's explicit default-forfeit score. Such a row is a
                # terminal administrative candidate, not a game with an
                # invented tip; its detail page still has to verify scope and
                # team identity before history can advance past it.
                if score is not None and _is_default_forfeit_score(score):
                    home, away = _pair(anchor, "calendar matchup")
                    games.append(
                        CalendarGame(
                            game_no=game_no,
                            season=season,
                            home_name=canonical_team_name(home),
                            away_name=canonical_team_name(away),
                            scheduled_utc=None,
                            phase=phase,
                            score=score,
                        )
                    )
                    continue
                if score is not None:
                    raise IdentityError(
                        f"{PROVIDER}: completed calendar game {game_no} has an unpinned "
                        f"{unpinned_kind} but no exact tip"
                    )
                unpinned_rows += 1
                # The calendar can publish a future pairing's multi-day window
                # or a day-only fixture before selecting one game tip. It is
                # not a canonical fixture: retain a visible, non-fatal coverage
                # record and do not invent a tip or attempt match detail. This
                # check intentionally precedes team parsing because future
                # bracket placeholders can have no assigned teams either.
                _gap(
                    _game_ref(season, game_no),
                    "official_schedule_time",
                    f"calendar game {game_no} has an unpinned {unpinned_kind} {when!r}; "
                    "no canonical game emitted",
                    reason=CoverageState.NOT_APPLICABLE,
                )
                continue
            home, away = _pair(anchor, "calendar matchup")
            games.append(
                CalendarGame(
                    game_no=game_no,
                    season=season,
                    home_name=canonical_team_name(home),
                    away_name=canonical_team_name(away),
                    scheduled_utc=_parse_when(when, f"calendar game {game_no}"),
                    phase=phase,
                    score=score,
                )
            )
    if len(set(game_numbers)) != len(game_numbers):
        raise IdentityError(f"{PROVIDER}: calendar has duplicate game numbers")
    if not games and not unpinned_rows:
        raise IdentityError(f"{PROVIDER}: calendar has no scoped games")
    return games


def _live_match_teams(root: _Node, season: int, game_no: int) -> Optional[tuple[str, str, str, str]]:
    """Read the current live-detail team contract without guessing from logos.

    Live ABA pages can replace the legacy clubs/result table with two scoped
    team links in rendered home/away order and visible labelled links to the
    page's ``home_stats_live`` and ``guest_stats_live`` sections.  Both pieces
    are required: image-only team links alone do not establish a display-name
    identity, and labels alone do not establish stable official team IDs.
    """

    labels: Dict[str, List[str]] = {"home": [], "away": []}
    for anchor in root.find_all(tag="a"):
        href = anchor.attrs.get("href", "")
        for side, fragment in (("home", "#home_stats_live"), ("away", "#guest_stats_live")):
            if href == fragment or href.endswith(fragment):
                label = canonical_team_name(anchor.text())
                if not label:
                    raise IdentityError(f"{PROVIDER}: match {game_no} live {side} label is empty")
                labels[side].append(label)

    if not labels["home"] and not labels["away"]:
        return None
    if len(labels["home"]) != 1 or len(labels["away"]) != 1:
        raise IdentityError(f"{PROVIDER}: match {game_no} has unresolved live home/away labels")

    expected = (season_key(season), LEAGUE_ID)
    team_ids: List[str] = []
    for anchor in root.find_all(tag="a"):
        # The live result header contains image-only, left-to-right home/away
        # team links.  Do not collect text links from commentary, comparison,
        # or any other page region.  Its displayed position is the official
        # home/away ordering; the independently labelled stats links above
        # supply the corresponding display names.
        if anchor.text() or anchor.find(tag="img") is None:
            continue
        match = re.search(r"/team/(\d+)/(\d+)/(\d+)/", anchor.attrs.get("href", ""))
        if match is None:
            continue
        team_id, sez, lea = (int(value) for value in match.groups())
        if (sez, lea) != expected:
            raise IdentityError(f"{PROVIDER}: match {game_no} live team is outside requested scope")
        team_ids.append(str(team_id))
    if len(team_ids) != 2 or team_ids[0] == team_ids[1]:
        raise IdentityError(f"{PROVIDER}: match {game_no} has unresolved live home/away team IDs")

    return team_ids[0], labels["home"][0], team_ids[1], labels["away"][0]


def _header_row_cells(root: _Node) -> List[_Node]:
    """Return the direct cells of the block's authoritative clubs/score row.

    The official clubs/results block renders one row whose single
    ``td.gameScore`` cell sits between the displayed home and away club
    cells. Anchoring the header on the score cell and reading only its two
    immediate flanking neighbours keeps responsive duplicates, navigation
    fragments and future extra cells out of the identity comparison.
    """

    block = root.find(tag="div", ident="match_clubs_and_results_info_table")
    if block is None:
        return []
    candidates: List[List[_Node]] = []
    for table in block.find_all(tag="table"):
        for row in table.direct("tr"):
            cells = row.direct("td", "th")
            score_positions = [
                index for index, cell in enumerate(cells) if "gameScore" in cell.classes()
            ]
            if len(score_positions) == 1:
                candidates.append(cells)
    # A second score-bearing row could be a responsive or navigation duplicate.
    # Its position does not establish authority, even if it happens to repeat
    # the same teams, so reject the whole shape rather than selecting first.
    return candidates[0] if len(candidates) == 1 else []


def _flanking_club_slots(cells: List[_Node]) -> Optional[tuple[_Node, _Node]]:
    """Return the two ``hidden-xs`` club cells flanking the score cell."""

    score_index = next(
        (index for index, cell in enumerate(cells) if "gameScore" in cell.classes()), None
    )
    if score_index is None or score_index == 0 or score_index + 1 >= len(cells):
        return None
    home_cell, away_cell = cells[score_index - 1], cells[score_index + 1]
    if "hidden-xs" not in home_cell.classes() or "hidden-xs" not in away_cell.classes():
        return None
    return home_cell, away_cell


def _slot_team(cell: _Node, expected: tuple[int, int], game_no: int) -> Optional[tuple[str, str]]:
    """Extract one scoped official team identity from a header club slot."""

    club = cell.find(tag="span", class_name="club")
    anchor = club.find(tag="a") if club else None
    match = re.search(r"/team/(\d+)/(\d+)/(\d+)/", anchor.attrs.get("href", "") if anchor else "")
    if anchor is None or match is None:
        return None
    team_id, sez, lea = (int(value) for value in match.groups())
    if (sez, lea) != expected:
        raise IdentityError(f"{PROVIDER}: match {game_no} team is outside requested scope")
    return str(team_id), canonical_team_name(anchor.text())


def _match_teams(root: _Node, season: int, game_no: int) -> tuple[str, str, str, str]:
    # A settled detail page has the original explicit clubs/result header. It
    # remains authoritative when present: completed pages can retain unrelated
    # live-fragment navigation in their source, whose labels must not override
    # that header. The live-specific contract below is solely a fallback for
    # the state transition that removes this header altogether.
    block = root.find(tag="div", ident="match_clubs_and_results_info_table")
    if block is None:
        live_teams = _live_match_teams(root, season, game_no)
        if live_teams is not None:
            return live_teams
        raise IdentityError(f"{PROVIDER}: match {game_no} has no clubs/result header")
    expected = (season_key(season), LEAGUE_ID)
    cells = _header_row_cells(root)
    slots = _flanking_club_slots(cells)
    if slots is None:
        # Fail closed: without the anchored score-flanked shape there is no
        # displayed home/away order to trust, so descendant scanning stays
        # forbidden however many team cells the page happens to contain.
        raise IdentityError(
            f"{PROVIDER}: match {game_no} header lacks the score-flanked club slots"
        )
    teams: List[tuple[str, str]] = []
    for cell in slots:
        team = _slot_team(cell, expected, game_no)
        if team is None:
            break
        teams.append(team)
    if len(teams) != 2 or teams[0][0] == teams[1][0]:
        raise IdentityError(f"{PROVIDER}: match {game_no} has unresolved home/away team IDs")
    return teams[0][0], teams[0][1], teams[1][0], teams[1][1]


def _match_scope(root: _Node, season: int, game_no: int) -> None:
    wanted = {"id": game_no, "sez": season_key(season), "lea": LEAGUE_ID}
    for key, expected in wanted.items():
        actual = _int(_hidden(root, f"match_data_{key}"), f"match_data_{key}")
        if actual != expected:
            raise IdentityError(f"{PROVIDER}: match scope {key}={actual} does not match {expected}")


def _match_scheduled_utc(root: _Node, game_no: int) -> str:
    info = root.find(tag="div", ident="basic_match_info")
    venue = info.find(tag="div", class_name="dateAndVenue_container") if info else None
    text = venue.text() if venue else ""
    match = re.search(
        r"(?:[A-Za-z]+, )?(\d{2}\.\d{2}\.\d{4} \d{2}:\d{2} (?:CET|CEST|Local time))",
        text,
    )
    if match is None:
        raise IdentityError(f"{PROVIDER}: match {game_no} has no readable scheduled timestamp")
    return _parse_when(match.group(1), f"match {game_no}")


def _match_actual(root: _Node, season: int, game_no: int) -> ActualResult:
    clubs = root.find(tag="div", ident="match_clubs_and_results_info_table")
    score_cell = clubs.find(tag="td", class_name="gameScore") if clubs else None
    final = re.fullmatch(r"(\d+)\s*:\s*(\d+)", score_cell.text() if score_cell else "")
    if final is None:
        raise IdentityError(f"{PROVIDER}: match {game_no} has no completed final")
    table = root.find(tag="table", ident="match_cetrtine_rezultat")
    body = table.find(tag="tbody") if table else None
    rows = (body.direct("tr") if body else []) or (table.direct("tr") if table else [])
    if len(rows) != 2:
        raise IdentityError(f"{PROVIDER}: match {game_no} period table shape is invalid")
    labels = [cell.text() for cell in rows[0].direct("td", "th")]
    values = [cell.text() for cell in rows[1].direct("td", "th")]
    if len(labels) != len(values) or labels[:4] != ["Q1", "Q2", "Q3", "Q4"]:
        raise IdentityError(f"{PROVIDER}: match {game_no} has invalid period labels {labels!r}")
    periods: List[tuple[int, int]] = []
    for label, value in zip(labels, values):
        score = re.fullmatch(r"(\d+)\s*:\s*(\d+)", value)
        if score is None or re.fullmatch(r"Q[1-4]|OT\d+", label) is None:
            raise IdentityError(f"{PROVIDER}: match {game_no} has malformed {label!r} period")
        periods.append((int(score.group(1)), int(score.group(2))))
    home_quarters = [float(home) for home, _away in periods[:4]]
    away_quarters = [float(away) for _home, away in periods[:4]]
    overtime = periods[4:]
    actual = ActualResult(
        period_kind=PeriodKind.QUARTERS,
        home_quarters=home_quarters,
        away_quarters=away_quarters,
        home_overtime=sum(home for home, _away in overtime) if overtime else None,
        away_overtime=sum(away for _home, away in overtime) if overtime else None,
        home_final=float(final.group(1)),
        away_final=float(final.group(2)),
        overtime_periods=len(overtime),
        source=f"{PROVIDER} match/{game_no}/{season_key(season)}/{LEAGUE_ID}",
    )
    valid, detail = actual.reconciles()
    if not valid:
        raise IdentityError(f"{PROVIDER}: match {game_no} does not reconcile: {detail}")
    return actual


def _match_final_score(root: _Node, game_no: int) -> tuple[int, int]:
    clubs = root.find(tag="div", ident="match_clubs_and_results_info_table")
    score_cell = clubs.find(tag="td", class_name="gameScore") if clubs else None
    final = re.fullmatch(r"(\d+)\s*:\s*(\d+)", score_cell.text() if score_cell else "")
    if final is None:
        raise IdentityError(f"{PROVIDER}: match {game_no} has no completed final")
    return int(final.group(1)), int(final.group(2))


def _period_data_is_absent(root: _Node) -> bool:
    """Whether official match detail has no period cells at all.

    The historical archive can retain the quarter-table shell for an
    administrative award. Empty rows/cells mean no period data; labels or any
    non-empty period cell still go through strict final reconciliation.
    """

    table = root.find(tag="table", ident="match_cetrtine_rezultat")
    if table is None:
        return True
    body = table.find(tag="tbody")
    rows = (body.direct("tr") if body else []) or table.direct("tr")
    return not any(
        cell.text()
        for row in rows
        for cell in row.direct("td", "th")
    )


def _match_content_root(root: _Node) -> Optional[_Node]:
    """Return the narrow common detail subtree for one official match page.

    A retroactive-registration sentence is authoritative only when it belongs
    to the event's own detail content. The full document can also contain site
    navigation, news, or unrelated copy, so a whole-page marker scan is not a
    valid event assertion. If the page no longer groups the primary event
    blocks beneath a concrete subtree, return ``None`` and leave the row on
    the existing fail-closed path.
    """

    basic_info = root.find(tag="div", ident="basic_match_info")
    clubs = root.find(tag="div", ident="match_clubs_and_results_info_table")
    if basic_info is None or clubs is None:
        return None
    blocks: List[_Node] = [basic_info, clubs]
    period_table = root.find(tag="table", ident="match_cetrtine_rezultat")
    if period_table is not None:
        blocks.append(period_table)
    ancestors: List[List[_Node]] = []
    for block in blocks:
        chain: List[_Node] = []
        node = block
        while node is not None:
            chain.append(node)
            node = node.parent
        ancestors.append(chain)
    shared = set(id(node) for node in ancestors[0])
    for chain in ancestors[1:]:
        shared &= {id(node) for node in chain}
    # ``ancestors[0]`` runs from the closest event block outwards, so the
    # first shared non-document node is the narrowest reliable event subtree.
    for node in ancestors[0]:
        if id(node) in shared and node.tag not in {"root", "html", "body"}:
            return node
    return None


def _has_retroactive_registration_marker(root: _Node) -> bool:
    """Find the official annulment sentence inside verified match content."""

    content = _match_content_root(root)
    if content is None:
        return False
    marker = "this match took place, but has been later registered with official result"
    nodes = [content, *content.find_all()]
    return any(
        node.tag in {"p", "div", "td", "i"} and marker in node.text().casefold()
        for node in nodes
    )


def _administrative_disposition(html: str, calendar: CalendarGame) -> Optional[AdministrativeDisposition]:
    """Classify a verified official default award without creating a Game.

    The classifier is intentionally event- and content-based. It contains no
    club, season, or score-list exception: a 20:0/0:20 merely opens this narrow
    branch. The page must still prove event scope, a distinct in-scope team-ID
    pair, and either state that a played game was later officially registered
    or retain no period cells, as a non-played default award does. Display-name
    equality remains mandatory for canonical played games; administrative
    history instead anchors identity to the official scoped event and team IDs
    so city/sponsor suffix drift cannot fabricate a blocking alias problem.
    Any other malformed result keeps failing closed through the normal
    historical-result gap.
    """

    if not _is_default_forfeit_score(calendar.score):
        return None
    root = _dom(html)
    _match_scope(root, calendar.season, calendar.game_no)
    if _match_final_score(root, calendar.game_no) != calendar.score:
        raise IdentityError(
            f"{PROVIDER}: match {calendar.game_no} final contradicts administrative calendar score"
        )
    if calendar.scheduled_utc is not None:
        match_tip = _match_scheduled_utc(root, calendar.game_no)
        if match_tip != calendar.scheduled_utc:
            raise IdentityError(
                f"{PROVIDER}: match {calendar.game_no} scheduled time contradicts calendar "
                f"({match_tip} != {calendar.scheduled_utc})"
            )
    home_id, _home_name, away_id, _away_name = _match_teams(root, calendar.season, calendar.game_no)
    if home_id == away_id:  # Defensive: _match_teams already rejects this.
        raise IdentityError(f"{PROVIDER}: match {calendar.game_no} has non-distinct team IDs")

    if _has_retroactive_registration_marker(root):
        disposition_kind = "retroactively_registered_official_result"
    elif _period_data_is_absent(root):
        disposition_kind = "official_default_award_without_periods"
    else:
        # A 20:0 is not enough on its own. A page that has a period table must
        # either reconcile as a genuine played final or expose the official
        # retroactive-registration statement above; malformed periods remain a
        # blocking integrity error.
        return None
    return AdministrativeDisposition(
        season_end_year=calendar.season,
        game_no=calendar.game_no,
        game_id=_game_ref(calendar.season, calendar.game_no),
        calendar_score=calendar.score,
        disposition_kind=disposition_kind,
        calendar_has_exact_tip=calendar.scheduled_utc is not None,
    )


def _match_game(html: str, calendar: CalendarGame, *, require_final: bool) -> Game:
    if calendar.scheduled_utc is None:
        raise IdentityError(
            f"{PROVIDER}: match {calendar.game_no} has no canonical calendar tip; "
            "administrative handling is required"
        )
    root = _dom(html)
    try:
        _match_scope(root, calendar.season, calendar.game_no)
        match_tip = _match_scheduled_utc(root, calendar.game_no)
        if match_tip != calendar.scheduled_utc:
            raise IdentityError(
                f"{PROVIDER}: match {calendar.game_no} scheduled time contradicts calendar "
                f"({match_tip} != {calendar.scheduled_utc})"
            )
        home_id, home_name, away_id, away_name = _match_teams(
            root, calendar.season, calendar.game_no
        )
        if (
            normalize_team_name(home_name) != normalize_team_name(calendar.home_name)
            or normalize_team_name(away_name) != normalize_team_name(calendar.away_name)
        ):
            raise IdentityError(
                f"{PROVIDER}: match {calendar.game_no} header team identity contradicts calendar"
            )
    except IdentityError as exc:
        # Bounded structural evidence for the rejection; it changes nothing
        # about the acceptance decision already made above.
        raise _reject_identity(exc, root, html, calendar.season, calendar.game_no) from exc
    actual = _match_actual(root, calendar.season, calendar.game_no) if require_final else None
    return Game(
        game_id=_game_ref(calendar.season, calendar.game_no),
        league=LEAGUE,
        season=_season_label(calendar.season),
        home_team_id=f"{PROVIDER}:team:{home_id}",
        away_team_id=f"{PROVIDER}:team:{away_id}",
        home_name=home_name,
        away_name=away_name,
        scheduled_utc=calendar.scheduled_utc,
        # Calendar finality is only an index signal here. ``actual`` stays
        # absent until the individual match page's periods reconcile.
        status=GameStatus.FINAL if calendar.has_final else GameStatus.SCHEDULED,
        phase=calendar.phase,
        provider_ids={PROVIDER: _provider_event_id(calendar.season, calendar.game_no)},
        actual=actual,
        evidence={
            PROVIDER: {
                "season_end_year": calendar.season,
                "season_key": season_key(calendar.season),
                "league_id": LEAGUE_ID,
                "game_no": calendar.game_no,
                "home_team_id": home_id,
                "away_team_id": away_id,
                "evidence": EVIDENCE,
            }
        },
    )


def _calendar(season: int, fetch: TextFetch) -> List[CalendarGame]:
    return parse_calendar(fetch(calendar_url(season)), season)


def calendar_final_count(
    season: int,
    fetch_factory=None,
    *,
    text_fetch: Optional[TextFetch] = None,
) -> int:
    """Count final-marked rows in one scoped calendar without fetching details."""

    del fetch_factory
    _reset_gaps()
    return sum(item.has_final for item in _calendar(season, _text_fetch(text_fetch)))


def discover_games(
    date_yyyymmdd: str,
    fetch_factory=None,
    *,
    text_fetch: Optional[TextFetch] = None,
    season: Optional[int] = None,
) -> List[Game]:
    """Discover one Belgrade-local ABA slate with stable team IDs.

    The calendar supplies fixture dates and event IDs; each target-day match
    header supplies stable team IDs. A malformed/unscoped header is a coverage
    gap, never a name-only canonical game.
    """
    del fetch_factory
    _reset_gaps()
    target = datetime.strptime(date_yyyymmdd.replace("-", ""), "%Y%m%d").date()
    season = season or season_end_year(target)
    fetch = _text_fetch(text_fetch)
    candidates = [
        game
        for game in _calendar(season, fetch)
        if game.scheduled_utc is not None
        and parse_utc(game.scheduled_utc).astimezone(ZoneInfo(SITE_TZ)).date() == target
    ]
    games: List[Game] = []
    for calendar in candidates:
        try:
            games.append(_match_game(fetch(match_url(calendar.game_no, season)), calendar, require_final=False))
        except Exception as exc:
            _gap(_game_ref(season, calendar.game_no), "official_schedule_identity", str(exc))
    return games


def fetch_recent_results(
    date_yyyymmdd: str,
    fetch_factory=None,
    *,
    text_fetch: Optional[TextFetch] = None,
    season: Optional[int] = None,
) -> List[Game]:
    """Return only official, reconciling ABA finals for one Belgrade-local day."""
    del fetch_factory
    _reset_gaps()
    target = datetime.strptime(date_yyyymmdd.replace("-", ""), "%Y%m%d").date()
    season = season or season_end_year(target)
    fetch = _text_fetch(text_fetch)
    finals: List[Game] = []
    for calendar in _calendar(season, fetch):
        if calendar.scheduled_utc is None:
            continue
        local_day = parse_utc(calendar.scheduled_utc).astimezone(ZoneInfo(SITE_TZ)).date()
        if local_day != target or not calendar.has_final:
            continue
        try:
            finals.append(_match_game(fetch(match_url(calendar.game_no, season)), calendar, require_final=True))
        except Exception as exc:
            _gap(_game_ref(season, calendar.game_no), "official_result", str(exc))
    return finals


def season_finals(
    season: int,
    *,
    start_after_game_no: int = 0,
    limit: Optional[int] = None,
    fetch_factory=None,
    text_fetch: Optional[TextFetch] = None,
) -> tuple[List[Game], List[int], bool, int]:
    """Fetch a bounded, monotonically ordered batch of official season finals.

    Returns ``(games, attempted_game_numbers, exhausted, calendar_final_count)``.
    The caller owns the durable cursor and advances it only after canonical
    writes; one malformed game therefore cannot silently skip future evidence.
    ``calendar_final_count`` covers the whole selected calendar, including
    final rows below a resumed cursor, so callers can detect a late-posted
    result instead of silently treating a completed season as immutable.
    """
    del fetch_factory
    _reset_gaps()
    if start_after_game_no < 0:
        raise ValueError("start_after_game_no must be non-negative")
    fetch = _text_fetch(text_fetch)
    completed = [item for item in _calendar(season, fetch) if item.has_final]
    candidates = [item for item in completed if item.game_no > start_after_game_no]
    candidates.sort(key=lambda item: item.game_no)
    batch = candidates if limit is None else candidates[: max(0, int(limit))]
    global _LAST_HISTORY_PROGRESS_GAME_NO
    games: List[Game] = []
    attempted: List[int] = []
    stopped_on_error = False
    for calendar in batch:
        attempted.append(calendar.game_no)
        try:
            detail = fetch(match_url(calendar.game_no, season))
            disposition = _administrative_disposition(detail, calendar)
            if disposition is not None:
                _LAST_ADMINISTRATIVE_DISPOSITIONS.append(disposition)
                _gap(
                    disposition.game_id,
                    "official_administrative_disposition",
                    (
                        f"calendar {disposition.calendar_score[0]}:{disposition.calendar_score[1]} "
                        f"classified as {disposition.disposition_kind}; "
                        "excluded from canonical played finals"
                    ),
                    reason=CoverageState.NOT_APPLICABLE,
                )
                _LAST_HISTORY_PROGRESS_GAME_NO = calendar.game_no
                continue
            games.append(_match_game(detail, calendar, require_final=True))
            _LAST_HISTORY_PROGRESS_GAME_NO = calendar.game_no
        except Exception as exc:
            _gap(_game_ref(season, calendar.game_no), "historical_official_result", str(exc))
            stopped_on_error = True
            break
    return games, attempted, not stopped_on_error and len(batch) == len(candidates), len(completed)


def smoke(
    league: League | str = LEAGUE,
    fetch_factory=None,
    *,
    text_fetch: Optional[TextFetch] = None,
    season: Optional[int] = None,
) -> Dict[str, object]:
    """Read one official season calendar without canonical writes."""
    value = league.value if isinstance(league, League) else str(league).strip().upper()
    if value != LEAGUE.value:
        raise ValueError(f"{PROVIDER} supports only {LEAGUE.value}, not {value!r}")
    del fetch_factory
    _reset_gaps()
    season = season or season_end_year(datetime.now(ZoneInfo(SITE_TZ)).date())
    games = _calendar(season, _text_fetch(text_fetch))
    return {
        "provider": PROVIDER,
        "league": LEAGUE.value,
        "verification": EVIDENCE,
        "season_end_year": season,
        "calendar_games": len(games),
        "calendar_finals": sum(game.has_final for game in games),
        "gaps": len(_LAST_GAPS),
    }


__all__ = [
    "AdministrativeDisposition",
    "EVIDENCE",
    "FIRST_SEASON_END_YEAR",
    "HOST",
    "LEAGUE",
    "LEAGUE_ID",
    "PROVIDER",
    "SITE_TZ",
    "calendar_final_count",
    "calendar_url",
    "discover_games",
    "fetch_recent_results",
    "is_enabled",
    "last_administrative_dispositions",
    "last_gaps",
    "last_history_progress_game_no",
    "last_quota",
    "match_url",
    "parse_calendar",
    "season_end_year",
    "season_finals",
    "season_key",
    "smoke",
]
