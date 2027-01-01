"""Fail-open, lightweight scheduler gate for unattended league runs.

The full daily pipeline deliberately does expensive acquisition, history
backfill, market construction, and settlement work.  External scheduler ticks
are more frequent than all of that work is needed.  This module is the small,
read-only decision layer placed in front of the workflow matrix.

A league is allowed to skip only when all of the following are true:

* its compact Git-authoritative operator state and performance summary parse;
* a bounded, current-day schedule source was read successfully;
* no unsettled/awaiting operator position requires reconciliation; and
* there is no unfrozen slate at or inside the documented 60-minute ticket
  decision window.

Any ambiguity is deliberately a reason to run the full pipeline.  In
particular, EuroLeague currently exposes only the adapter's whole-season
schedule endpoint, not a verified date-bounded endpoint.  Fetching that on
every half-hour tick would only disguise an expensive acquisition as a gate,
so EuroLeague is conservatively fail-open until such a source is verified.

This module has no third-party dependencies.  Keeping the gate dependency-free
lets the Actions gate job make its decision before installing DuckDB or the
full project package.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, time, timedelta, timezone
import json
import os
import re
from pathlib import Path
from time import sleep
from typing import Any, Callable, Iterable, Optional
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from zoneinfo import ZoneInfo

from ingestion.league_registry import SPECS
from ingestion.providers._cba_aes import Undecryptable, decrypt_body
from ingestion.providers.fiba_euroleague_w_contract import (
    COMPETITION_CODE,
    COMPETITION_ID,
    GDAP_BASE_URL,
    KEY_HEADER,
    KEY_PAGE_URL,
    PUBLIC_FALLBACK_SUBSCRIPTION_KEY,
    SCHEDULE_ENDPOINT,
    game_datetime_utc,
    has_complete_team_identity,
    has_unassigned_team_slot,
    page_subscription_key,
    schedule_status,
)

SCHEMA_VERSION = "magolide.adaptive-gate"
#: The tip-minus-120-minute safety cutoff is deliberate, including for the
#: late-posting "orange" lanes (NBL/WCBA/WNBL/ABA/Israel), whose boards lose
#: 43-58% of decision dates to prices not existing at tip-120 (issue #334,
#: provider-side posting). A later bound (e.g. tip-90) was evaluated and
#: rejected: every measured pool in those lanes is negative, so seating
#: more of their legs would only buy more losing tickets. Pre-registered
#: condition for revisiting: a lane shows positive settled-pick ROI over
#: >= 100 graded legs, then trial tip-90 for that lane alone. Keep this in
#: step with forecasting.operator.TICKET_DECISION_LEAD_TIME.
DECISION_LEAD_MINUTES = 120
# Freezes written under the previous one-hour lead remain readable evidence;
# see the matching legacy tuple in forecasting.operator.
LEGACY_DECISION_LEAD_MINUTES = (60,)
# Ticket publication hours live in the league registry (LeagueSpec
# .ticket_publication_local_time) so this gate and forecasting.operator read one
# source. Most leagues publish at midday Johannesburg time; NCAA women's
# basketball publishes at 21:00 SAST (14:00 ET) because US bookmakers routinely
# open NCAA_W spreads and totals late morning to early afternoon ET; NBA G
# League has no fixed hour and decides at the safety cutoff because its only
# book price joins inside the pre-tip window. Earlier fixtures always use the
# tip-minus-120-minute safety cutoff. The midday constant below is the
# dataclass default for configs built without a registry spec (tests, probes).
TICKET_PUBLICATION_TIMEZONE = "Africa/Johannesburg"
TICKET_PUBLICATION_LOCAL_TIME = time(hour=12)
HTTP_TIMEOUT_SECONDS = 15
MAX_RESPONSE_BYTES = 5 * 1024 * 1024
COVERAGE_GAP_MARKER_SCHEMA = "magolide.coverage_gap_marker"
HISTORICAL_CARD_RE = re.compile(r"^(picks|auto_tickets)_(\d{4}-\d{2}-\d{2})\.txt$")
# Bounded recovery lookback for legacy/unfrozen public text cards. Real open
# paper tickets (`auto_tickets_performance.json`) and real frozen fixtures
# (`pick_lifecycle_state.json`) wake independently without an age limit; this
# cap stops unrecoverable pre-lifecycle cards (e.g. 10-day-old unfrozen/TBD
# residues) from waking lanes on every hourly tick forever.
HISTORICAL_PENDING_CARD_MAX_AGE_DAYS = 7
_ESPN_PLACEHOLDER_TEAM_RE = re.compile(
    r"^(?:tbd|tba)(?:\s+#?\d+)?$|^(?:winner|loser)\s+of\b",
    re.IGNORECASE,
)
# Keep this aligned with the recovery utility. It deliberately detects rendered
# grades only, never explanatory prose mentioning a pending observation.
PENDING_GRADE_RE = re.compile(r"(?:grade=|\[\s*)PENDING\b|⏳\s+PENDING\b")
# The temporary 2026-11-20/21 marker format is opaque to Git readers. It is
# not a ticket or forecast signal, but it must wake the serialized publisher so
# the bounded report-only recovery can replace it with retained readable text.
COMPACT_PICK_CARD_MARKER = b"Ma Golide compact pick lifecycle marker\n"
# Public browser-bundle fallback for the documented CBA data response format;
# it is not a repository credential. An operator may override it for a rotated
# public format through CBA_DECRYPT_KEY without exposing the value in reports.
PUBLIC_CBA_AES_KEY = b"uVayqL4ONKjFbVzQ"

# The FIBA wire contract (including public-key fallback and status mapping) is
# shared with the full provider above.  This gate imports only its stdlib-only
# contract module, preserving its dependency-free early-workflow role.

# This is kept in the same order as the workflow matrix so its JSON ``include``
# rows can be consumed directly by GitHub Actions.
#: Reason stems that need no new forecast state: the lane is awake to settle, to
#: reconcile history, or to retry a source that did not answer. Any other reason
#: -- a draft, a freeze, a ticket window -- means the full pipeline must run.
#:
#: This exists because a tick used to cost the same whether a lane had a live
#: slate or not: on 2026-11-25 all 13 lanes ran the full pipeline (history
#: replay, forecast, freeze, results, tuner) to produce two live scans, and ten of
#: them discovered nothing at all. Wall clock grew past an hour per tick while the
#: scheduler kept dispatching.
SETTLEMENT_ONLY_REASON_STEMS: tuple[str, ...] = (
    "pending_settlement",
    "result_reconciliation",
    "frozen_pick_settlement_due",
    "historical_",
    "settlement_view_refresh_due",
    "coverage_gap_publication_due",
    "coverage_gap_scan_failed",
    "schedule_uncertain",
    "environment_error",
)


def is_settlement_only_reasons(reasons: Iterable[str]) -> bool:
    """Whether every due reason can be served without a new forecast scan.

    Fails safe: an unrecognised reason means the full pipeline runs. A lane is
    only allowed the cheap tick when *nothing* it owes needs fresh forecast,
    freeze or ticket state.
    """

    rows = [str(reason) for reason in reasons]
    if not rows:
        return False
    return all(
        any(reason.startswith(stem) for stem in SETTLEMENT_ONLY_REASON_STEMS)
        for reason in rows
    )


@dataclass(frozen=True)
class LeagueGateConfig:
    label: str
    # CLI/workflow spelling retained at the outer boundary. ``league_key`` is
    # the canonical enum value used for every persisted-state comparison.
    league: str
    league_key: str
    state_key: str
    acquisition_timezone: str
    schedule_source: str
    #: Registry lane status, mirrored so the gate can refuse a dark lane
    #: without reaching back into the spec table for every decision.
    status: str = "active"
    status_detail: str = ""
    #: Dated-ticket publication time in TICKET_PUBLICATION_TIMEZONE, mirrored
    #: from the registry spec.  ``None`` is a lane with no fixed publication
    #: hour: it decides at the first-slate-tip-minus-120-minute safety cutoff.
    ticket_publication_local_time: Optional[time] = TICKET_PUBLICATION_LOCAL_TIME

    @property
    def is_schedulable(self) -> bool:
        return self.status == "active"

    @property
    def lane_reason(self) -> str:
        if self.is_schedulable:
            return ""
        return f"lane_{self.status}: {self.status_detail}"


LEAGUES: tuple[LeagueGateConfig, ...] = tuple(
    LeagueGateConfig(
        spec.label,
        # Keep the established workflow spelling as a boundary alias; the
        # daily CLI immediately normalises it to League.EUROLEAGUE.
        "EuroLeague" if spec.league.value == "EUROLEAGUE" else spec.league.value,
        spec.league.value,
        spec.state_key,
        spec.acquisition_timezone,
        spec.gate_schedule_source,
        status=spec.status.value,
        status_detail=spec.status_detail,
        ticket_publication_local_time=spec.ticket_publication_local_time,
    )
    for spec in SPECS
)


class GateUncertain(RuntimeError):
    """A condition which must make the gate run the full pipeline."""


@dataclass(frozen=True)
class ScheduleGame:
    """The minimal schedule fact the gate needs; never canonical evidence."""

    scheduled_utc: datetime
    status: str
    # Source event identity is used only to wake a per-fixture draft/freeze
    # lifecycle. Empty remains supported for hermetic legacy schedule tests.
    game_id: str = ""


@dataclass
class GateDecision:
    """One league's read-only gate decision."""

    config: LeagueGateConfig
    target_date: str
    should_run: bool
    reasons: tuple[str, ...]
    scheduled_game_count: int | None

    @property
    def mode(self) -> str:
        """``settle_only`` when this tick owes no new forecast state."""

        if not self.should_run:
            return "idle"
        return "settle_only" if is_settlement_only_reasons(self.reasons) else "full"

    def as_dict(self) -> dict[str, Any]:
        return {
            "label": self.config.label,
            "league": self.config.league,
            "league_key": self.config.league_key,
            "state_key": self.config.state_key,
            "target_date": self.target_date,
            "lane_status": self.config.status,
            "should_run": self.should_run,
            "reasons": list(self.reasons),
            "mode": self.mode,
            "scheduled_game_count": self.scheduled_game_count,
        }

    def matrix_row(self) -> dict[str, str]:
        return {
            "label": self.config.label,
            "league": self.config.league,
            "league_key": self.config.league_key,
            "state_key": self.config.state_key,
            "target_date": self.target_date,
            "gate_reason": "; ".join(self.reasons),
            "mode": self.mode,
        }


ScheduleFetcher = Callable[[LeagueGateConfig, str], Iterable[ScheduleGame]]


def utc_now() -> datetime:
    """Return a second-precision aware UTC instant for stable reports."""

    return datetime.now(timezone.utc).replace(microsecond=0)


def _parse_utc(value: Any, *, context: str) -> datetime:
    if not isinstance(value, str) or not value.strip():
        raise GateUncertain(f"{context} has no timestamp")
    try:
        parsed = datetime.fromisoformat(value.strip().replace("Z", "+00:00"))
    except ValueError as exc:
        raise GateUncertain(f"{context} timestamp is invalid") from exc
    if parsed.tzinfo is None:
        raise GateUncertain(f"{context} timestamp has no timezone")
    return parsed.astimezone(timezone.utc)


def target_date_for(config: LeagueGateConfig, now: datetime) -> str:
    """Return today's date in the same acquisition timezone as ``daily.py``."""

    if now.tzinfo is None:
        raise ValueError("gate clock must be timezone-aware")
    return now.astimezone(ZoneInfo(config.acquisition_timezone)).strftime("%Y-%m-%d")


def _ticket_decision_cutoff(
    config: LeagueGateConfig, target_date: str, games: Iterable[ScheduleGame]
) -> datetime | None:
    """Return the league card cutoff, bounded by the first game's safety window.

    A lane with a publication hour decides at ``min(publication, first tip -
    DECISION_LEAD_MINUTES)``.  A lane without one (``ticket_publication_local_time
    is None``) decides at the safety cutoff itself: its lines only join inside
    the pre-tip window, so an earlier, fixed hour would freeze a no-bet on an
    unpriced slate and make every later price audit-only evidence.
    """

    try:
        target_day = datetime.strptime(target_date, "%Y-%m-%d").date()
    except ValueError as exc:  # pragma: no cover - target dates are internal ISO facts
        raise GateUncertain("target date is invalid") from exc
    tips = [
        game.scheduled_utc.astimezone(timezone.utc)
        for game in games
        if game.status in {"scheduled", "live"}
    ]
    if not tips:
        return None
    safety_cutoff = min(tips) - timedelta(minutes=DECISION_LEAD_MINUTES)
    publication_time = config.ticket_publication_local_time
    if publication_time is None:
        return safety_cutoff
    publication = datetime.combine(
        target_day, publication_time, tzinfo=ZoneInfo(TICKET_PUBLICATION_TIMEZONE)
    ).astimezone(timezone.utc)
    return min(publication, safety_cutoff)


def _coverage_gap_marker_path(state_dir: Path, target_date: str) -> Path:
    return state_dir / f"coverage_gap_{target_date}.json"


def _read_coverage_marker(
    state_dir: Path, *, config: LeagueGateConfig, target_date: str
) -> dict[str, Any] | None:
    """Load today's coverage marker, validating identity before any use."""

    marker_path = _coverage_gap_marker_path(state_dir, target_date)
    if not marker_path.exists():
        return None
    marker = _read_json(marker_path, description="coverage-gap marker")
    if (
        marker.get("schema_version") != COVERAGE_GAP_MARKER_SCHEMA
        or marker.get("league") != config.league_key
        or marker.get("target_date") != target_date
    ):
        raise GateUncertain("coverage-gap marker has an unknown identity or schema")
    status = marker.get("status")
    if status is None:
        # Markers written before the status field existed are unambiguously
        # source-unavailable lanes: that was the only kind the writer produced.
        if marker.get("schedule_source") == "source_unavailable":
            status = "source_unavailable"
        else:
            raise GateUncertain("coverage-gap marker has an unknown status")
    if status not in {"source_unavailable", "scan_failed"}:
        raise GateUncertain("coverage-gap marker has an unknown status")
    return marker


def _scan_failed_reasons(
    state_dir: Path, *, config: LeagueGateConfig, target_date: str
) -> list[str]:
    """Surface a failed scan as a retry, never as permission to skip.

    ``scan_failed`` means the lane has a source and the source did not answer
    usefully: a provider error, an empty season code, a refused page. Unlike a
    ``source_unavailable`` marker this must not stand the lane down for the day —
    a source can recover inside the hour — so the reason is returned and the lane
    runs again. On 2026-11-25 nine lanes scanned zero rows and published no
    marker at all, so the operator could not tell an empty slate from a dead
    source; the marker now exists and the gate repeats its detail every tick.

    Source-unavailable lanes keep their own throttle; this never double-reports
    them.
    """

    if config.schedule_source == "source_unavailable":
        return []
    marker = _read_coverage_marker(state_dir, config=config, target_date=target_date)
    if marker is None or marker.get("status") != "scan_failed":
        return []
    detail = str(marker.get("detail") or "").strip()
    return [f"coverage_gap_scan_failed: {detail}" if detail else "coverage_gap_scan_failed"]


def _source_unavailable_reasons(
    state_dir: Path, *, config: LeagueGateConfig, target_date: str
) -> list[str]:
    """Throttle known-unavailable lanes without inventing an empty schedule.

    A Git-durable marker records that today's explicit CoverageGap was already
    published. Existing ticket or pick-lifecycle work still wins over the
    marker; unreadable/missing evidence remains a run decision.
    """

    marker_path = _coverage_gap_marker_path(state_dir, target_date)
    if not marker_path.exists():
        return ["coverage_gap_publication_due"]
    marker = _read_coverage_marker(state_dir, config=config, target_date=target_date)
    if marker is not None and marker.get("status") == "scan_failed":
        detail = str(marker.get("detail") or "").strip()
        return [
            f"coverage_gap_scan_failed: {detail}" if detail else "coverage_gap_scan_failed"
        ]
    if marker is not None and marker.get("schedule_source") != "source_unavailable":
        raise GateUncertain("coverage-gap marker has an unknown identity or schema")
    # The gate cannot discover a source-unavailable fixture itself. A dated
    # durable text card is therefore proof of a manually supplied lifecycle
    # that needs the full pipeline rather than permission to skip it as an
    # empty slate. The corresponding structured JSON stays cache/artifact-only.
    if (state_dir / f"picks_{target_date}.txt").is_file():
        return ["source_unavailable_pick_lifecycle_due"]
    return ()


def _inline_frozen_game_ids(
    lifecycle: dict[str, Any], *, config: LeagueGateConfig, target_date: str
) -> set[str]:
    """Validate and return one date's immutable inline fixture snapshots."""

    frozen_by_date = lifecycle.get("frozen_by_date", {})
    if not isinstance(frozen_by_date, dict):
        raise GateUncertain("pick lifecycle state has invalid frozen fixture locks")
    frozen = frozen_by_date.get(target_date, {})
    if not isinstance(frozen, dict):
        raise GateUncertain("pick lifecycle state has invalid frozen fixture date locks")
    frozen_ids: set[str] = set()
    for game_id, payload in frozen.items():
        if not isinstance(payload, dict) or str(game_id) != str(payload.get("game_id") or ""):
            raise GateUncertain("pick lifecycle state has an invalid frozen fixture lock")
        if (
            payload.get("schema_version") != "magolide.pick_freeze"
            or payload.get("target_date") != target_date
            or payload.get("league") != config.league_key
            or not isinstance(payload.get("rows"), list)
        ):
            raise GateUncertain("pick lifecycle state has an invalid frozen fixture payload")
        tip = _parse_utc(payload.get("scheduled_utc"), context="frozen pick fixture")
        cutoff = _parse_utc(payload.get("decision_cutoff_utc"), context="frozen pick cutoff")
        frozen_at = _parse_utc(payload.get("frozen_at"), context="frozen pick timestamp")
        accepted_cutoffs = {
            tip - timedelta(minutes=lead)
            for lead in (DECISION_LEAD_MINUTES, *LEGACY_DECISION_LEAD_MINUTES)
        }
        if cutoff not in accepted_cutoffs or not cutoff <= frozen_at < tip:
            raise GateUncertain("pick lifecycle state has an invalid frozen fixture cutoff")
        frozen_ids.add(str(game_id))
    return frozen_ids


def _pick_lifecycle_reasons(
    state_dir: Path,
    *,
    config: LeagueGateConfig,
    target_date: str,
    games: Iterable[ScheduleGame],
    now: datetime,
) -> list[str]:
    """Decide whether draft, fixture-freeze, or frozen-result work is due."""

    reasons: list[str] = []
    games = list(games)
    lifecycle_path = state_dir / "pick_lifecycle_state.json"
    lifecycle = None
    frozen_game_ids: set[str] = set()
    if lifecycle_path.exists():
        lifecycle = _read_json(lifecycle_path, description="pick lifecycle state")
        if lifecycle.get("schema_version") != "magolide.pick_lifecycle_state":
            raise GateUncertain("pick lifecycle state has an unknown schema")
        if lifecycle.get("league") != config.league_key:
            raise GateUncertain("pick lifecycle state belongs to a different or unknown league")
        frozen_game_ids = _inline_frozen_game_ids(
            lifecycle, config=config, target_date=target_date
        )
    # One early run publishes the current-day draft; after that the gate wakes
    # only at each fixture's own pre-tip window or for result reconciliation.
    if (
        any(game.game_id for game in games)
        and not (state_dir / f"picks_{target_date}.txt").is_file()
    ):
        reasons.append("pick_draft_publication_due")
    for game in games:
        if game.status not in {"scheduled", "live"}:
            continue
        tip = game.scheduled_utc.astimezone(timezone.utc)
        if (
            game.game_id
            and tip - timedelta(minutes=DECISION_LEAD_MINUTES) <= now < tip
            and game.game_id not in frozen_game_ids
        ):
            reasons.append("fixture_pick_freeze_due")
            break
    if lifecycle is None:
        return reasons
    pending = lifecycle.get("pending_frozen_games")
    if not isinstance(pending, list):
        raise GateUncertain("pick lifecycle state has invalid pending_frozen_games")
    for item in pending:
        if not isinstance(item, (list, tuple)) or len(item) != 2:
            raise GateUncertain("pick lifecycle state has invalid pending fixture")
        tip = _parse_utc(item[1], context="frozen pick fixture")
        if tip <= now:
            reasons.append("frozen_pick_settlement_due")
            break
    return reasons


def _read_json(path: Path, *, description: str) -> dict[str, Any]:
    try:
        raw = json.loads(path.read_text())
    except FileNotFoundError as exc:
        raise GateUncertain(f"missing {description}") from exc
    except (OSError, json.JSONDecodeError) as exc:
        raise GateUncertain(f"unreadable {description}") from exc
    if not isinstance(raw, dict):
        raise GateUncertain(f"invalid {description}")
    return raw


def _nonnegative_int(value: Any, *, field: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 0:
        raise GateUncertain(f"invalid performance field {field}")
    return value


def _load_operator_summary(
    state_dir: Path, *, league: str
) -> tuple[dict[str, Any], dict[str, Any]]:
    state = _read_json(state_dir / "auto_tickets_state.json", description="operator state")
    performance = _read_json(
        state_dir / "auto_tickets_performance.json", description="operator performance"
    )
    if not isinstance(state.get("frozen_by_date"), dict):
        raise GateUncertain("operator state has invalid frozen_by_date")
    if performance.get("league") != league:
        raise GateUncertain("operator performance belongs to a different or unknown league")
    # The current compact schema always writes all of these.  Treat an older
    # or partial summary as unknown rather than accidentally assuming no work.
    for field in (
        "pending_positions",
        "pending_accas",
        "pending_singles",
        "awaiting_game_legs",
        "unresolved_result_legs",
        "result_unresolvable_legs",
    ):
        _nonnegative_int(performance.get(field), field=field)
    return state, performance


def _validate_sidecar(
    path: Path,
    *,
    target_date: str,
    league: str,
    no_bet: bool,
) -> None:
    decision = _read_json(path, description=f"frozen decision {path.name}")
    date = decision.get("target_date") if no_bet else decision.get("date")
    if date != target_date or decision.get("league") != league:
        raise GateUncertain(f"frozen decision identity mismatch for {target_date}")
    if no_bet:
        if decision.get("status") != "frozen_no_bet":
            raise GateUncertain(f"invalid no-bet decision for {target_date}")
    elif decision.get("status") != "frozen":
        raise GateUncertain(f"invalid ticket decision for {target_date}")


def date_is_frozen(
    state_dir: Path,
    state: dict[str, Any],
    *,
    target_date: str,
    league: str,
) -> bool:
    """Return whether today's decision is durably frozen and internally sound.

    A ticket lock without its matching immutable receipt is not enough to skip
    a run. No-bet evidence is instead embedded in its durable state lock, so a
    missing per-date sidecar cannot create artifact bloat or a false no-work
    decision.
    """

    locks = state["frozen_by_date"]
    lock = locks.get(target_date)
    decision_path = state_dir / f"auto_tickets_{target_date}_decision.json"
    withdrawn_path = state_dir / f"auto_tickets_{target_date}_withdrawn.json"

    if lock is None:
        if decision_path.exists() or withdrawn_path.exists():
            raise GateUncertain(f"decision sidecar lacks a state lock for {target_date}")
        return False
    if not isinstance(lock, dict) or lock.get("final") is not True:
        raise GateUncertain(f"invalid state lock for {target_date}")

    if lock.get("withdrawn") is True:
        withdrawal = _read_json(withdrawn_path, description=f"withdrawn decision {target_date}")
        if (
            withdrawal.get("withdrawn") is not True
            or withdrawal.get("target_date") != target_date
            or withdrawal.get("decision_id") != lock.get("decision_id")
        ):
            raise GateUncertain(f"invalid withdrawn sidecar for {target_date}")
        return True
    if lock.get("no_bet") is True:
        if decision_path.exists():
            raise GateUncertain(f"no-bet lock conflicts with ticket receipt for {target_date}")
        decision = lock.get("no_bet_decision")
        if (
            not isinstance(decision, dict)
            or decision.get("target_date") != target_date
            or decision.get("league") != league
            or decision.get("status") != "frozen_no_bet"
            or decision.get("decision_id") != lock.get("decision_id")
        ):
            raise GateUncertain(f"invalid inline no-bet decision for {target_date}")
        return True
    _validate_sidecar(decision_path, target_date=target_date, league=league, no_bet=False)
    return True


def _pending_reasons(performance: dict[str, Any]) -> list[str]:
    pending_positions = sum(
        _nonnegative_int(performance[field], field=field)
        for field in ("pending_positions", "pending_accas", "pending_singles")
    )
    waiting_for_results = sum(
        _nonnegative_int(performance[field], field=field)
        for field in (
            "awaiting_game_legs",
            "unresolved_result_legs",
            "result_unresolvable_legs",
        )
    )
    reasons = []
    if pending_positions:
        reasons.append("pending_settlement")
    if waiting_for_results:
        reasons.append("result_reconciliation")
    return reasons


def _historical_pending_card_reasons(state_dir: Path, *, target_date: str) -> list[str]:
    """Wake recovery when an earlier public card still displays a real grade.

    Structured dated pick ledgers are intentionally cache/artifact-only, so a
    cold runner cannot inspect their rows before the full pipeline starts. The
    Git-durable cards are sufficient to request a *bounded recovery attempt*.
    Only a recovered original ledger permits normal lifecycle rendering to
    settle a row; if retained evidence is absent, the operator's missing-ledger
    guards leave the historical card untouched. This catches unfrozen pick
    cards and audit-only auto-ticket shadow cards that have no receipt/no-bet
    sidecar, categories not represented in performance.
    """

    reasons: list[str] = []
    target_day = datetime.strptime(target_date, "%Y-%m-%d").date()
    try:
        cards = sorted(path for path in state_dir.iterdir() if path.is_file())
    except FileNotFoundError:
        return reasons
    except OSError as exc:
        raise GateUncertain("cannot inspect historical operator cards") from exc
    for path in cards:
        match = HISTORICAL_CARD_RE.fullmatch(path.name)
        if match is None:
            continue
        kind, card_date = match.groups()
        # ISO dates have chronological lexical order. Future/current cards
        # must remain draft-capable and are intentionally outside recovery.
        if card_date >= target_date:
            continue
        card_day = datetime.strptime(card_date, "%Y-%m-%d").date()
        if (target_day - card_day).days > HISTORICAL_PENDING_CARD_MAX_AGE_DAYS:
            continue
        try:
            has_pending_grade = PENDING_GRADE_RE.search(path.read_text(encoding="utf-8")) is not None
        except OSError as exc:
            raise GateUncertain(f"cannot read historical {kind} card {card_date}") from exc
        if has_pending_grade:
            reasons.append(f"historical_{kind}_reconciliation_due:{card_date}")
    return reasons


def _legacy_compact_pick_card_reasons(state_dir: Path) -> list[str]:
    """Wake the publisher to replace an opaque legacy dated-card marker.

    A compact marker is presentation debt rather than a forecast/ticket input.
    Its card content is recovered later by the publisher from a selected Git
    snapshot or a verified release asset; the gate only ensures an otherwise
    idle external tick reaches that serialized migration.
    """

    try:
        cards = sorted(state_dir.glob("picks_*.txt")) if state_dir.is_dir() else []
        for path in cards:
            if path.is_symlink() or not path.is_file() or not HISTORICAL_CARD_RE.fullmatch(path.name):
                continue
            if path.read_bytes().startswith(COMPACT_PICK_CARD_MARKER):
                return ["legacy_compact_pick_card_restore_due"]
    except OSError as exc:
        raise GateUncertain("cannot read legacy compact pick card") from exc
    return []


def _settlement_view_reasons(state_dir: Path, performance: dict[str, Any]) -> list[str]:
    """Wake a lane when its public receipt card lags settled compact state.

    Decision JSON stays immutable. The dated ``.txt`` card is intentionally a
    derived settlement view, so a completed receipt must be re-rendered if it
    is absent or still advertises a pending position after all grades settle.
    Malformed history is state uncertainty rather than a false no-work result.
    """

    history = performance.get("history") or []
    if not isinstance(history, list):
        raise GateUncertain("operator performance has invalid history")
    state = _read_json(state_dir / "auto_tickets_state.json", description="operator state")
    locks = state.get("frozen_by_date")
    if not isinstance(locks, dict):
        raise GateUncertain("operator state has invalid frozen date locks")
    reasons: list[str] = []
    settled_fields = (
        "pending_positions",
        "pending_accas",
        "pending_singles",
        "awaiting_game_legs",
        "unresolved_result_legs",
        "result_unresolvable_legs",
    )
    for row in history:
        if not isinstance(row, dict):
            raise GateUncertain("operator performance history has an invalid row")
        date = row.get("date")
        if not isinstance(date, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", date):
            raise GateUncertain("operator performance history has an invalid date")
        if any(_nonnegative_int(row.get(field), field=f"history.{field}") for field in settled_fields):
            continue
        receipt = state_dir / f"auto_tickets_{date}_decision.json"
        lock = locks.get(date)
        if (isinstance(lock, dict) and lock.get("no_bet") is True) or not receipt.is_file():
            continue
        card = state_dir / f"auto_tickets_{date}.txt"
        try:
            text = card.read_text(encoding="utf-8")
        except FileNotFoundError:
            reasons.append(f"settlement_view_refresh_due:{date}")
            continue
        except OSError as exc:
            raise GateUncertain(f"cannot read settlement view {date}") from exc
        # The renderer uses this stable grade label in both ticket headers and
        # legs. A zero-pending compact receipt with the label still present is
        # provably a stale human view, not a new ticket decision.
        if "PENDING" in text:
            reasons.append(f"settlement_view_refresh_due:{date}")
    return reasons


def evaluate_league(
    config: LeagueGateConfig,
    *,
    state_root: Path,
    now: datetime,
    schedule_fetcher: ScheduleFetcher,
) -> GateDecision:
    """Evaluate one league, never returning a skip after uncertainty.

    ``schedule_fetcher`` is injectable so ordinary tests are entirely
    hermetic.  Exceptions from it are intentionally folded into a run decision
    rather than propagated to the workflow as an unsafe skipped matrix.
    """

    target_date = target_date_for(config, now)
    state_dir = state_root / config.state_key
    reasons: list[str] = []
    schedule_count: int | None = None

    # A dark lane is decided before any state read or schedule probe.  Its
    # reason is reported so the absence is visible and explained, and the
    # schedule fetcher is never called: a retired lane must not cost a request
    # or invent an authoritative empty slate.
    if not config.is_schedulable:
        return GateDecision(
            config,
            target_date,
            False,
            (config.lane_reason,),
            None,
        )

    try:
        state, performance = _load_operator_summary(state_dir, league=config.league_key)
        frozen = date_is_frozen(
            state_dir, state, target_date=target_date, league=config.league_key
        )
        reasons.extend(_pending_reasons(performance))
        reasons.extend(_settlement_view_reasons(state_dir, performance))
        reasons.extend(_historical_pending_card_reasons(state_dir, target_date=target_date))
        reasons.extend(_legacy_compact_pick_card_reasons(state_dir))
        reasons.extend(_scan_failed_reasons(state_dir, config=config, target_date=target_date))
    except GateUncertain as exc:
        return GateDecision(
            config, target_date, True, (f"state_uncertain: {exc}",), schedule_count
        )

    if config.schedule_source == "source_unavailable":
        try:
            # There is no compliant schedule probe to call. Do not represent
            # that as an authoritative empty slate; only skip once today's
            # explicit CoverageGap is Git durable and no lifecycle work exists.
            reasons.extend(
                _pick_lifecycle_reasons(
                    state_dir,
                    config=config,
                    target_date=target_date,
                    games=(),
                    now=now,
                )
            )
            reasons.extend(
                _source_unavailable_reasons(
                    state_dir, config=config, target_date=target_date
                )
            )
        except GateUncertain as exc:
            return GateDecision(
                config,
                target_date,
                True,
                tuple(dict.fromkeys([*reasons, f"state_uncertain: {exc}"])),
                schedule_count,
            )
        unique_reasons = tuple(dict.fromkeys(reasons))
        return GateDecision(
            config,
            target_date,
            bool(unique_reasons),
            unique_reasons or ("no_work",),
            schedule_count,
        )

    try:
        games = list(schedule_fetcher(config, target_date))
        schedule_count = len(games)
        for game in games:
            if not isinstance(game, ScheduleGame):
                raise GateUncertain("schedule source returned an invalid game")
            if game.scheduled_utc.tzinfo is None:
                raise GateUncertain("schedule source returned a timezone-naive tip")
            if game.status not in {"scheduled", "live", "final"}:
                raise GateUncertain("schedule source returned an unknown game status")
    except (ImportError, ModuleNotFoundError) as exc:
        # Not schedule evidence. A missing dependency in the gate's own runner is
        # an environment failure and must not be recorded as a property of the
        # timetable -- on 2026-11-25 both Japan lanes read
        # `schedule_uncertain: No module named 'requests'` and went dark for a
        # reason that no schedule had anything to do with, while preflight in the
        # same run passed 1672 tests. Fail open (the lane still runs) but label
        # the cause so the operator sees CI rot, not a league without fixtures.
        detail = str(exc).strip() or type(exc).__name__
        return GateDecision(
            config,
            target_date,
            True,
            tuple(dict.fromkeys([*reasons, f"environment_error: {detail}"])),
            schedule_count,
        )
    except Exception as exc:  # fail open for provider/network/parser uncertainty
        detail = str(exc).strip() or type(exc).__name__
        return GateDecision(
            config,
            target_date,
            True,
            tuple(dict.fromkeys([*reasons, f"schedule_uncertain: {detail}"])),
            schedule_count,
        )

    try:
        reasons.extend(
            _pick_lifecycle_reasons(
                state_dir,
                config=config,
                target_date=target_date,
                games=games,
                now=now,
            )
        )
    except GateUncertain as exc:
        return GateDecision(
            config,
            target_date,
            True,
            tuple(dict.fromkeys([*reasons, f"state_uncertain: {exc}"])),
            schedule_count,
        )
    if not frozen:
        decision_cutoff = _ticket_decision_cutoff(config, target_date, games)
        # Once the publication cutoff arrives, wake the lane until it records an
        # immutable ticket or no-bet.  If the run arrives late it will record
        # the explicit missed-window no-bet rather than creating a post-tip
        # position.  A no-game slate stays idle after its normal draft work.
        if decision_cutoff is not None and now >= decision_cutoff:
            reasons.append("ticket_creation_or_acquisition_due")

    unique_reasons = tuple(dict.fromkeys(reasons))
    return GateDecision(config, target_date, bool(unique_reasons), unique_reasons or ("no_work",), schedule_count)


def evaluate_gate(
    *,
    state_root: Path,
    now: datetime | None = None,
    schedule_fetcher: ScheduleFetcher | None = None,
    force_all_reason: str | None = None,
) -> list[GateDecision]:
    """Evaluate the registry-driven league matrix, with explicit force-open mode."""

    current = now or utc_now()
    if current.tzinfo is None:
        raise ValueError("gate clock must be timezone-aware")
    if force_all_reason:
        # Forcing the gate open is a scheduling override, not a revival: a
        # retired or off-season lane stays out of the matrix even when an
        # operator asks for a full rehearsal, and says why.
        return [
            GateDecision(
                config,
                target_date_for(config, current),
                config.is_schedulable,
                (force_all_reason,) if config.is_schedulable else (config.lane_reason,),
                None,
            )
            for config in LEAGUES
        ]
    fetch = schedule_fetcher or fetch_schedule
    return [
        evaluate_league(config, state_root=state_root, now=current, schedule_fetcher=fetch)
        for config in LEAGUES
    ]


def report_for(decisions: Iterable[GateDecision], *, generated_utc: datetime) -> dict[str, Any]:
    """Serialise decisions for Actions outputs and the human gate summary."""

    rows = list(decisions)
    include = [row.matrix_row() for row in rows if row.should_run]
    return {
        "schema_version": SCHEMA_VERSION,
        "generated_utc": generated_utc.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "decision_lead_minutes": DECISION_LEAD_MINUTES,
        "run_any": bool(include),
        "matrix": {"include": include},
        "decisions": [row.as_dict() for row in rows],
    }


def _transport_detail(exc: BaseException) -> str:
    """Name a failed request for the gate reason, with the HTTP status when there is one.

    The bare type name cannot separate a blocked or throttled endpoint (HTTP 403,
    429, 503) from a dropped connection (URLError), and that distinction is what
    decides whether re-asking can help -- and, for the operator, whether the
    provider is refusing us or the path to it is broken. On 2026-12-09 the NBA
    lane was dark with ``schedule request failed (HTTPError)``, which named
    neither the status nor the cause.
    """

    if isinstance(exc, HTTPError):
        return f"HTTPError {exc.code}"
    return type(exc).__name__


def _read_limited_response(
    url: str,
    *,
    headers: dict[str, str] | None = None,
    timeout: float | None = None,
) -> str:
    request = Request(
        url,
        headers={"User-Agent": "MaGolideAdaptiveGate/1.0", **(headers or {})},
    )
    # The optional timeout keeps every existing caller byte-identical (the
    # gate-wide HTTP_TIMEOUT_SECONDS); only the ESPN ladder passes a shorter,
    # bounded per-attempt budget.
    effective_timeout = HTTP_TIMEOUT_SECONDS if timeout is None else timeout
    try:
        with urlopen(request, timeout=effective_timeout) as response:  # noqa: S310 public fixed hosts
            body = response.read(MAX_RESPONSE_BYTES + 1)
    except Exception as exc:
        raise GateUncertain(f"schedule request failed ({_transport_detail(exc)})") from exc
    if len(body) > MAX_RESPONSE_BYTES:
        raise GateUncertain("schedule response exceeded gate size limit")
    try:
        return body.decode("utf-8")
    except UnicodeDecodeError as exc:
        raise GateUncertain("schedule response was not UTF-8") from exc


def _read_json_response(
    url: str,
    *,
    headers: dict[str, str] | None = None,
    timeout: float | None = None,
) -> Any:
    try:
        if timeout is None:
            return json.loads(_read_limited_response(url, headers=headers))
        return json.loads(_read_limited_response(url, headers=headers, timeout=timeout))
    except json.JSONDecodeError as exc:
        raise GateUncertain("schedule response was not JSON") from exc


def _bal_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    """One BAL day from the season blob embedded in bal.nba.com/schedule.

    The blob holds the whole season, so the gate reads one page and keeps the
    rows whose UTC tip falls on the target date. State is derived from scores
    (a settled basketball game cannot be 0-0) rather than from the unverified
    ``gameStatus`` code.
    """

    from ingestion.providers import bal

    html = _read_limited_response(bal.SCHEDULE_URL)
    payload = bal.extract_schedule(html)
    games: list[ScheduleGame] = []
    for group in bal._game_dates(payload):
        for row in group.get("games") or []:
            if not isinstance(row, dict):
                continue
            stamp = row.get("gameDateTimeUTC")
            if not isinstance(stamp, str) or not stamp.startswith(target_date):
                continue
            game_id = str(row.get("gameId") or "").strip()
            if not game_id:
                continue
            home = (row.get("homeTeam") or {}).get("score")
            away = (row.get("awayTeam") or {}).get("score")
            postponed = str(row.get("postponedStatus") or "N").strip().upper() == "P"
            if postponed:
                continue
            played = (
                isinstance(home, (int, float))
                and isinstance(away, (int, float))
                and (home > 0 or away > 0)
            )
            status = "final" if played else "scheduled"
            tip = datetime.fromisoformat(stamp.replace("Z", "+00:00"))
            games.append(
                ScheduleGame(
                    scheduled_utc=tip.astimezone(timezone.utc),
                    status=status,
                    game_id=f"BAL-{game_id}",
                )
            )
    return games


def _bcl_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    """One BCL day from the FIBA GDAP season index (one call, filtered here).

    The index is not date-parameterised, so the gate reads it once and keeps the
    rows whose UTC tip falls on the target date. An unclassifiable status skips
    the row rather than asserting a state the gate cannot act on.
    """

    from ingestion.providers import bcl
    from ingestion.providers.fiba_euroleague_w_contract import schedule_status

    url = bcl.schedule_url()
    body = _read_json_response(url, headers=bcl.request_headers())
    rows = body if isinstance(body, list) else None
    if rows is None and isinstance(body, dict):
        rows = body.get("value") if isinstance(body.get("value"), list) else None
    if rows is None:
        raise GateUncertain("BCL GDAP index has no row list")
    games: list[ScheduleGame] = []
    for row in rows:
        if not isinstance(row, dict):
            continue
        stamp = row.get("gameDateTimeUTC")
        if not isinstance(stamp, str) or not stamp.startswith(target_date):
            continue
        if row.get("teamA") is None or row.get("teamB") is None:
            continue
        status = schedule_status(row)
        if status not in ("scheduled", "live", "final"):
            continue
        game_id = row.get("gameId")
        if game_id is None:
            continue
        tip = datetime.fromisoformat(
            stamp[:-1] + "+00:00" if stamp.endswith(("Z", "z")) else stamp
        )
        if tip.tzinfo is None:
            tip = tip.replace(tzinfo=timezone.utc)
        games.append(
            ScheduleGame(
                scheduled_utc=tip.astimezone(timezone.utc),
                status=status,
                game_id=f"BCL-{int(game_id)}",
            )
        )
    return games


def _bleague_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    """One B.League day from the site's server-rendered slate, one division.

    The slate is asked for in JST terms and already carries the tip time and the
    status text, so the gate needs two page reads and no per-game snapshot. A
    page with no recognisable game block fails open rather than asserting an
    empty slate.
    """

    from ingestion.providers import bleague

    day = datetime.strptime(target_date.replace("-", ""), "%Y%m%d")
    local_day = (day.replace(tzinfo=timezone.utc) + timedelta(hours=9)).date()
    games: list[ScheduleGame] = []
    seen: set[str] = set()
    for offset in (0, 1):
        tab = bleague.tab_for(config.league_key)
        url = bleague.schedule_url(local_day + timedelta(days=offset), tab)
        blocks = bleague.parse_slate(_read_limited_response(url))
        if not blocks:
            raise GateUncertain("B.LEAGUE schedule page has no recognisable game block")
        for block in blocks:
            key = block["schedule_key"]
            if key in seen or not block["tip_local"]:
                continue
            try:
                hour, minute = (int(part) for part in block["tip_local"].split(":"))
                tip = datetime(
                    local_day.year, local_day.month, local_day.day, hour, minute
                ) + timedelta(days=offset)
            except (TypeError, ValueError):
                continue
            tip = tip.replace(tzinfo=timezone(timedelta(hours=9)))
            if tip.astimezone(timezone.utc).strftime("%Y-%m-%d") != target_date:
                continue
            seen.add(key)
            games.append(
                ScheduleGame(
                    scheduled_utc=tip.astimezone(timezone.utc),
                    status=bleague.status_from_text(block["status_text"]),
                    game_id=f"BLEAGUE-{key}",
                )
            )
    return games


def _tbf_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    """One TBF day from the federation's daily-matches route (no key).

    The route is keyed by Turkey local date and answers every competition the
    federation runs in one body, so the gate reads the two local dates a UTC
    target day can span and keeps only BSL rows whose UTC tip lands inside it.
    An unreadable body fails open instead of asserting an empty slate.
    """

    day = datetime.strptime(target_date.replace("-", ""), "%Y%m%d")
    local_day = (day.replace(tzinfo=timezone.utc) + timedelta(hours=3)).date()
    games: list[ScheduleGame] = []
    seen: set[str] = set()
    for offset in (0, 1):
        url = (
            "https://miniappapi.tbf.org.tr/webapi-service/api/Match/get-daily-matches"
            f"?match_date={(local_day + timedelta(days=offset)).isoformat()}"
        )
        body = _read_json_response(url, headers={"Accept": "application/json"})
        if not isinstance(body, dict) or not isinstance(body.get("data"), list):
            raise GateUncertain("TBF get-daily-matches has no data list")
        for group in body["data"]:
            matches = group.get("matches") if isinstance(group, dict) else None
            for row in matches or []:
                if not isinstance(row, dict):
                    continue
                if str(row.get("activityCode") or "").strip().lower() != "bsl":
                    continue
                match_id = row.get("matchId")
                if match_id is None:
                    continue
                key = str(int(float(match_id)))
                if key in seen:
                    continue
                try:
                    tip = datetime.fromisoformat(str(row.get("matchDate") or "").strip())
                except ValueError:
                    continue
                if tip.tzinfo is None:
                    tip = tip.replace(tzinfo=timezone(timedelta(hours=3)))
                if tip.astimezone(timezone.utc).strftime("%Y-%m-%d") != target_date:
                    continue
                seen.add(key)
                played = str(row.get("matchStatusId") or "").strip()
                games.append(
                    ScheduleGame(
                        scheduled_utc=tip.astimezone(timezone.utc),
                        status="final" if played in {"1", "1.0"} else "scheduled",
                        game_id=f"TBF-{key}",
                    )
                )
    return games


def _kbl_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    """One KBL day from the documented date-window route (no key, two headers).

    The host answers a window inside one calendar year in a single request, so
    the half-hour gate reads exactly the KST target day plus the UTC day either
    side of it -- never a season. Rows whose tip falls outside the target UTC
    date are dropped, and an unreadable body fails open instead of asserting an
    empty slate.

    ``season`` is deliberately absent.  It takes a *seasonCode* (49 is
    2026-2027), not an end year; the 2026-11-23 audit that
    :mod:`ingestion.providers.kbl` records established that any year answers
    ``[]``.  This gate sent one anyway, so every KBL day read as an empty slate
    and the lane acquired no games in 732 runs.
    """

    day = datetime.strptime(target_date.replace("-", ""), "%Y%m%d")
    local = day.replace(tzinfo=timezone.utc) + timedelta(hours=9)
    start = (local - timedelta(days=1)).strftime("%Y%m%d")
    end = (local + timedelta(days=1)).strftime("%Y%m%d")
    url = f"https://api.kbl.or.kr/match/list?fromDate={start}&toDate={end}"
    body = _read_json_response(url, headers={"Channel": "WEB", "TeamCode": "XX"})
    rows = body if isinstance(body, list) else None
    if rows is None and isinstance(body, dict):
        for key in ("data", "list", "games", "items"):
            if isinstance(body.get(key), list):
                rows = body[key]
                break
    if rows is None:
        raise GateUncertain("KBL match/list has no recognisable row list")
    games: list[ScheduleGame] = []
    for row in rows:
        if not isinstance(row, dict):
            continue
        raw_date = str(row.get("game_date") or "").replace("-", "")
        raw_start = str(row.get("game_start") or "").strip().zfill(4)
        if len(raw_date) != 8 or not raw_date.isdigit() or not raw_start.isdigit():
            continue
        tip = datetime.strptime(raw_date + raw_start, "%Y%m%d%H%M").replace(
            tzinfo=timezone(timedelta(hours=9))
        )
        status = (
            "final"
            if str(row.get("is_ended") or "0").strip() == "1"
            else "live"
            if str(row.get("is_started") or "0").strip() == "1"
            else "scheduled"
        )
        games.append(
            ScheduleGame(
                scheduled_utc=tip,
                status=status,
                game_id=f"KBL-{row.get('gmkey')}",
            )
        )
    return [
        game
        for game in games
        if game.scheduled_utc.astimezone(timezone.utc).strftime("%Y-%m-%d")
        == target_date
    ]


# ESPN gate transport budget. The ladder exists because one dropped request
# used to darken a lane for the whole hour: since the 2026-12-08 23:45 UTC tick
# a single URLError on the NBA scoreboard read the lane as
# `schedule_uncertain` every hour while the G League lane, hitting the same
# host in the same process, kept succeeding. Retrying a bounded number of
# times on *transport* errors only, with a per-attempt timeout under the
# gate-wide one, keeps the worst case per league well inside the tick
# interval: 3 x 10s attempts + 2s of backoff + one 10s mirror read = 42.5s.
ESPN_GATE_ATTEMPTS = 3
ESPN_GATE_ATTEMPT_TIMEOUT_SECONDS = min(HTTP_TIMEOUT_SECONDS, 10)
ESPN_GATE_RETRY_BACKOFF_SECONDS = (0.5, 1.5)
# Verified mirror of the site/v2 scoreboard document: live-checked on
# 2026-12-10 for every ESPN gate league, the mirror's parsed ``_espn_games``
# output (ids, order, states) equals the primary route's for the same date,
# so no adapter or duplicate parsing exists. The cdn.espn.com/core route was
# rejected during verification -- its date filter returns different event
# sets for the NCAA lanes and 404s for the NBL -- and sports.core.api returns
# per-event $ref links that would turn one bounded read into N+1 fetches.
ESPN_GATE_ALTERNATE_HOST = "https://site.web.api.espn.com"
# Transport error names the bounded reader can wrap. ``socket.timeout`` is the
# pre-3.10 spelling of ``TimeoutError`` and is only seen in hand-raised reader
# failures (tests); a bare ``HTTPError`` name without a code is treated as
# transient because the real reader always wraps the error as ``__cause__``,
# where the status code is classified precisely.
_ESPN_TRANSIENT_ERROR_NAMES = frozenset({"URLError", "TimeoutError", "socket.timeout", "HTTPError"})


class _ESPNTransportExhausted(GateUncertain):
    """Every bounded attempt on one ESPN route hit a transient transport error.

    Distinguishable from semantic uncertainty so ``_espn_schedule`` may spend
    one mirror read on it; callers outside this module still catch a plain
    ``GateUncertain`` and the emitted reason keeps its ``schedule_uncertain``
    stem, so a provider outage can never escalate a lane to the full pipeline.
    """


def _espn_transient_transport(exc: GateUncertain) -> str | None:
    """A label for the retryable transport error behind a failed read, else None.

    Semantic failures -- not JSON, size limit, schema drift -- return None: the
    endpoint answered and re-asking cannot improve the answer, so those are
    never retried and never routed to the mirror. Real reads wrap the transport
    error as ``__cause__``; patched readers (tests) raise the reader's standard
    wording without a cause, so the wrapped type name is recognised from the
    message as well, keeping the ladder behind the same seam.
    """
    cause = exc.__cause__
    if isinstance(cause, HTTPError):
        return f"HTTPError {cause.code}" if (cause.code == 429 or cause.code >= 500) else None
    if isinstance(cause, (URLError, TimeoutError)):  # socket.timeout is TimeoutError on 3.10+
        return type(cause).__name__
    message = str(exc)
    prefix = "schedule request failed ("
    if message.startswith(prefix) and message.endswith(")"):
        detail = message[len(prefix) : -1]
        name, _, code = detail.partition(" ")
        if name in _ESPN_TRANSIENT_ERROR_NAMES:
            if name == "HTTPError" and code.isdigit():
                # Status is learned from the reader's own wording: 429 and 5xx can
                # recover on a retry, any other status is the endpoint refusing us.
                status = int(code)
                return detail if (status == 429 or status >= 500) else None
            return detail
    return None


def _espn_read_with_retry(url: str, *, label: str) -> Any:
    """One ESPN gate read behind a bounded transient-transport retry ladder.

    At most ``ESPN_GATE_ATTEMPTS`` attempts with short fixed backoff between
    them -- no jitter, no unbounded loop, and a per-attempt timeout under the
    gate-wide budget so a fully wedged lane still answers inside the tick.
    """
    last_error: GateUncertain | None = None
    transport = "read error"
    for attempt in range(1, ESPN_GATE_ATTEMPTS + 1):
        try:
            return _read_json_response(url, timeout=ESPN_GATE_ATTEMPT_TIMEOUT_SECONDS)
        except GateUncertain as exc:
            cause_label = _espn_transient_transport(exc)
            if cause_label is None:
                raise  # the endpoint answered; the answer is not schedule evidence
            last_error = exc
            transport = cause_label
            if attempt < ESPN_GATE_ATTEMPTS:
                sleep(ESPN_GATE_RETRY_BACKOFF_SECONDS[attempt - 1])
    raise _ESPNTransportExhausted(
        f"espn {label} scoreboard unreachable after {ESPN_GATE_ATTEMPTS} attempts ({transport})"
    ) from last_error


def _espn_scoreboard_url(
    config: LeagueGateConfig,
    target_date: str | None,
    *,
    host: str = "https://site.api.espn.com",
) -> str:
    suffix: str
    if config.league == "NBA":
        slug, suffix = "nba", "limit=100"
    elif config.league == "WNBA":
        slug, suffix = "wnba", "limit=100"
    elif config.league == "NCAA_M":
        slug, suffix = "mens-college-basketball", "groups=50&limit=500"
    elif config.league == "NCAA_W":
        slug, suffix = "womens-college-basketball", "groups=50&limit=500"
    elif config.league == "AUSTRALIA_NBL":
        # ESPN's own NBL competition route (league UID 55); date-bounded, so
        # the half-hour gate may read it directly.
        slug, suffix = "nbl", "limit=100"
    elif config.league == "NBA_G_LEAGUE":
        # Validated separately from NBA: this is ESPN's NBA G League route,
        # not the NBA scoreboard with a group filter.
        slug, suffix = "nba-development", "limit=100"
    else:  # pragma: no cover - guarded by LEAGUES
        raise GateUncertain("unsupported ESPN league")
    date_query = f"dates={target_date.replace('-', '')}&" if target_date else ""
    return (
        f"{host}/apis/site/v2/sports/basketball/{slug}/"
        f"scoreboard?{date_query}{suffix}"
    )


def _espn_event_is_placeholder(competition: dict[str, Any]) -> bool:
    """Return whether an ESPN competition carries an unresolved TBD bracket slot."""
    competitors = competition.get("competitors")
    if not isinstance(competitors, list):
        return False
    for competitor in competitors:
        if not isinstance(competitor, dict):
            continue
        team = competitor.get("team")
        if not isinstance(team, dict):
            continue
        team_id = team.get("id")
        if team_id is not None and str(team_id).strip().startswith("-"):
            return True
        for field in ("displayName", "shortDisplayName", "name"):
            if field in team and team.get(field) is not None:
                text = str(team.get(field) or "").strip()
                if _ESPN_PLACEHOLDER_TEAM_RE.match(text):
                    return True
        if "displayName" in team and not str(team.get("displayName") or "").strip():
            return True
    return False


def _espn_games(payload: Any) -> list[ScheduleGame]:
    if not isinstance(payload, dict) or not isinstance(payload.get("events"), list):
        raise GateUncertain("ESPN scoreboard lacks an events list")
    games: list[ScheduleGame] = []
    for event in payload["events"]:
        if not isinstance(event, dict):
            raise GateUncertain("ESPN scoreboard has an invalid event")
        competitions = event.get("competitions")
        if not isinstance(competitions, list) or len(competitions) != 1:
            raise GateUncertain("ESPN event lacks exactly one competition")
        competition = competitions[0]
        if not isinstance(competition, dict):
            raise GateUncertain("ESPN competition is invalid")
        if _espn_event_is_placeholder(competition):
            continue
        status = ((competition.get("status") or {}).get("type") or {}).get("state")
        mapped_status = {"pre": "scheduled", "in": "live", "post": "final"}.get(status)
        if mapped_status is None:
            raise GateUncertain("ESPN event has an unknown state")
        event_id = str(event.get("id") or "").strip()
        if not event_id:
            raise GateUncertain("ESPN event lacks an identity")
        games.append(
            ScheduleGame(
                _parse_utc(competition.get("date") or event.get("date"), context="ESPN event"),
                mapped_status,
                event_id,
            )
        )
    return games


def _espn_alternate_games(
    config: LeagueGateConfig, target_date: str, exhausted: _ESPNTransportExhausted
) -> list[ScheduleGame]:
    """One bounded read of the verified mirror host after the primary died.

    The mirror serves the same site/v2 document, so ``_espn_games`` parses it
    unchanged. After a transport-dead primary, an empty mirror slate is still
    uncertainty and never 'no work': the gate cannot know what the transport
    failure hid. A schema-drifted mirror answer also stays uncertain -- it is
    read through the same parser and fails on the first attempt exactly as the
    primary would.
    """
    url = _espn_scoreboard_url(config, target_date, host=ESPN_GATE_ALTERNATE_HOST)
    try:
        payload = _read_json_response(url, timeout=ESPN_GATE_ATTEMPT_TIMEOUT_SECONDS)
    except GateUncertain as fallback_error:
        detail = _espn_transient_transport(fallback_error) or type(fallback_error).__name__
        raise GateUncertain(
            f"{exhausted}; mirror scoreboard read also failed ({detail})"
        ) from fallback_error
    games = _espn_games(payload)
    if not games:
        raise GateUncertain(f"{exhausted}; mirror scoreboard answered with no events")
    return games


def _espn_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    label = config.league.lower()
    try:
        games = _espn_games(
            _espn_read_with_retry(_espn_scoreboard_url(config, target_date), label=label)
        )
    except _ESPNTransportExhausted as exhausted:
        return _espn_alternate_games(config, target_date, exhausted)
    if games:
        return games
    # A valid empty date-filtered payload is not sufficient proof that no work
    # exists. Corroborate it once with ESPN's unfiltered current scoreboard;
    # any same-local-date event means the date endpoint is uncertain and the
    # gate must run rather than skip a fixture's freeze window.
    unfiltered = _espn_games(
        _espn_read_with_retry(_espn_scoreboard_url(config, None), label=label)
    )
    wanted = datetime.strptime(target_date, "%Y-%m-%d").date()
    zone = ZoneInfo(config.acquisition_timezone)
    if any(game.scheduled_utc.astimezone(zone).date() == wanted for game in unfiltered):
        raise GateUncertain("empty ESPN date-filtered scoreboard conflicts with current scoreboard")
    return []


def _cba_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    del config
    url = f"https://data-server.cbaleague.com/api/schedules/day?auto=0&day={target_date}"
    body = _read_limited_response(url, headers={"Referer": "https://www.cbaleague.com/data/"})
    key = os.environ.get("CBA_DECRYPT_KEY", "").encode() or PUBLIC_CBA_AES_KEY
    try:
        rows = decrypt_body(body, key)
    except Undecryptable as exc:
        raise GateUncertain("CBA schedule body did not decrypt") from exc
    if not isinstance(rows, list):
        raise GateUncertain("CBA schedule did not return a list")
    games: list[ScheduleGame] = []
    for row in rows:
        if not isinstance(row, dict):
            raise GateUncertain("CBA schedule has an invalid row")
        status_value = row.get("status")
        mapped_status = {1: "scheduled", "1": "scheduled", 4: "final", "4": "final"}.get(
            status_value
        )
        if mapped_status is None:
            raise GateUncertain("CBA schedule has an unknown status")
        raw_time = row.get("scheduleTime")
        if not isinstance(raw_time, str):
            raise GateUncertain("CBA schedule row has no scheduleTime")
        try:
            tip = datetime.strptime(raw_time.strip(), "%Y-%m-%d %H:%M:%S").replace(
                tzinfo=ZoneInfo("Asia/Shanghai")
            )
        except ValueError as exc:
            raise GateUncertain("CBA scheduleTime is invalid") from exc
        schedule_id = str(row.get("scheduleId") or "").strip()
        if not schedule_id:
            raise GateUncertain("CBA schedule row lacks scheduleId")
        games.append(ScheduleGame(tip.astimezone(timezone.utc), mapped_status, schedule_id))
    return games


def _fiba_schedule_payload(url: str) -> Any:
    """Read GDAP via header auth, refreshing the public page key only on need."""

    headers = {KEY_HEADER: PUBLIC_FALLBACK_SUBSCRIPTION_KEY, "Accept": "application/json"}
    try:
        return _read_json_response(url, headers=headers)
    except GateUncertain as first_error:
        # A rotated public browser key is operational uncertainty, not a reason
        # to silently skip a league. Refresh once without ever placing it in a
        # URL, then let any failure become the gate's normal fail-open path.
        page = _read_limited_response(KEY_PAGE_URL)
        refreshed = page_subscription_key(page)
        if not refreshed:
            raise GateUncertain("FIBA public key refresh did not expose a valid key") from first_error
        return _read_json_response(url, headers={KEY_HEADER: refreshed, "Accept": "application/json"})


def _fiba_elw_schedule(config: LeagueGateConfig, target_date: str) -> list[ScheduleGame]:
    """Read assigned FIBA ELW fixtures and fail open on status/schema drift."""

    url = f"{GDAP_BASE_URL}/{SCHEDULE_ENDPOINT}?gdapCompetitionId={COMPETITION_ID}"
    payload = _fiba_schedule_payload(url)
    if not isinstance(payload, list) or not payload:
        raise GateUncertain("FIBA EuroLeague Women schedule lacks a non-empty game list")
    wanted = datetime.strptime(target_date, "%Y-%m-%d").date()
    games: list[ScheduleGame] = []
    for row in payload:
        if not isinstance(row, dict):
            raise GateUncertain("FIBA EuroLeague Women schedule has an invalid row")
        competition = row.get("competition")
        if (
            not isinstance(competition, dict)
            or competition.get("competitionId") != COMPETITION_ID
            or competition.get("competitionCode") not in {None, COMPETITION_CODE}
        ):
            raise GateUncertain("FIBA EuroLeague Women schedule row is outside competition 209127")
        if has_unassigned_team_slot(row):
            # Future bracket placeholders cannot create a ticket or canonical
            # fixture. Do not require their still-unassigned timestamp before
            # skipping them; the full provider emits the coverage telemetry.
            continue
        try:
            tip = game_datetime_utc(row.get("gameDateTimeUTC"))
        except ValueError as exc:
            raise GateUncertain("FIBA EuroLeague Women game timestamp is invalid") from exc
        if tip.astimezone(ZoneInfo(config.acquisition_timezone)).date() != wanted:
            continue
        if not has_complete_team_identity(row):
            raise GateUncertain("FIBA EuroLeague Women row has incomplete assigned team identity")
        status = schedule_status(row)
        if status not in {"scheduled", "live", "final"}:
            raise GateUncertain(f"FIBA EuroLeague Women row has {status} status")
        game_id = str(row.get("gameId") or "").strip()
        if not game_id:
            raise GateUncertain("FIBA EuroLeague Women row lacks gameId")
        games.append(ScheduleGame(tip, status, f"fiba-elw-{COMPETITION_ID}-{game_id}"))
    return games


def fetch_schedule(config: LeagueGateConfig, target_date: str) -> Iterable[ScheduleGame]:
    """Read one bounded league-day schedule, or fail open when none exists."""

    if config.schedule_source == "espn":
        return _espn_schedule(config, target_date)
    if config.schedule_source == "kbl":
        return _kbl_schedule(config, target_date)
    if config.schedule_source == "tbf":
        return _tbf_schedule(config, target_date)
    if config.schedule_source == "bleague":
        return _bleague_schedule(config, target_date)
    if config.schedule_source == "bcl":
        return _bcl_schedule(config, target_date)
    if config.schedule_source == "bal":
        return _bal_schedule(config, target_date)
    if config.schedule_source == "cba":
        return _cba_schedule(config, target_date)
    if config.schedule_source == "fiba_elw":
        return _fiba_elw_schedule(config, target_date)
    if config.schedule_source == "euroleague":
        # The adapter's only verified endpoint is a whole-season feed.  Do not
        # call it from a half-hour gate and claim this job is lightweight.
        raise GateUncertain("EuroLeague has no verified date-bounded schedule source")
    if config.schedule_source == "betexplorer_fixtures":
        # One whole-season fixtures table is the only route these lanes have;
        # a half-hour gate must fail open rather than pull it and call the read
        # a probe.  Running the lane costs the same single request.
        raise GateUncertain(
            f"{config.label} has no date-bounded gate source: its fixtures "
            "table is season-wide"
        )
    if config.schedule_source == "lba":
        # The calendar route always serves the league's current focus day; a
        # target date has no verified date-bounded source, so the gate fails
        # open rather than calling a focus-day fetch a probe.
        raise GateUncertain("Italy LBA has no verified date-bounded gate source")
    if config.schedule_source == "israel_ibl":
        # The board route is season-wide (cYear + board). A half-hour gate must
        # fail open rather than pull a whole season and call it a probe.
        raise GateUncertain("Israel Premier League has no verified date-bounded gate source")
    if config.schedule_source == "acb":
        # ACB's calendar route is season-scoped and identity is resolved from a
        # per-game header; a half-hour gate must fail open rather than fetch a
        # whole season and call it a probe.
        raise GateUncertain("ACB has no verified date-bounded gate source")
    if config.schedule_source == "aba_liga":
        # ABA's externally referenced calendar route is season-wide. The full
        # pipeline owns its identity/detail checks; a half-hour gate must fail
        # open rather than duplicate an HTML parser and call a whole season a
        # probe.
        raise GateUncertain("ABA League has no independent date-bounded gate source")
    raise GateUncertain("no gate schedule source is configured")
