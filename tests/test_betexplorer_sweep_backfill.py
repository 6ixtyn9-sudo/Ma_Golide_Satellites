"""BetExplorer results-index sweep: reconciled finals for the aggregator-match lanes.

Every rule is pinned against injected pages: identity by match code, kickoff from the
match page (JSON-LD first, the site clock line as fallback), the settlement parser's
own refusal of a split that does not add up, store-before-cursor reads, a budget paid
per fetched page, ``no_start`` rows that retry until a streak aborts the run, and no
cursor movement on a dry run.
"""
from __future__ import annotations

from dataclasses import replace
from datetime import datetime
from zoneinfo import ZoneInfo

import pytest

from ingestion.duckdb_store import DuckDBStore
from ingestion.http import HttpError
from ingestion.models import ActualResult, CoverageState, Game, GameStatus, League, PeriodKind
from ingestion.pipeline import AGGREGATOR_MATCH_LEAGUES, Pipeline, PipelineConfig
from ingestion.providers import betexplorer_results, betexplorer_sweep

LEAGUE = League.GREECE_BASKET_LEAGUE
BASE = "https://www.betexplorer.com/basketball/greece/basket-league/"
INDEX_URL = BASE + "results/"


def _index(rows: list[tuple[str, str, str, str, str]]) -> str:
    body = "".join(
        "<tr>"
        f'<td class="h-text-left"><a href="/basketball/greece/basket-league/{slug}/{code}/" '
        f'class="in-match"><span>{home}</span> - <span>{away}</span></a></td>'
        f'<td class="table-main__result">{score}</td>'
        "</tr>"
        for slug, code, home, away, score in rows
    )
    return f"<html><table class='table-main'>{body}</table></html>"


def _match_page(
    final: str,
    split: str | None,
    *,
    start: str | None = "2026-12-05T15:00:00+01:00",
    clock: str | None = None,
) -> str:
    parts = ["<html><head>"]
    if start is not None:
        parts += [
            '<script type="application/ld+json">{',
            '"@context": "https://schema.org", "@type": "SportsEvent",',
            f'"startDate": "{start}"',
            "}</script>",
        ]
    parts.append("</head><body>")
    if clock is not None:
        parts.append(f"<div>{clock}</div>")
    parts.append(f"<div>{final}</div>")
    if split is not None:
        parts.append(f"<div>({split})</div>")
    parts.append("</body></html>")
    return "".join(parts)


PAGE_A = _match_page("86:71", "22:16, 34:16, 17:13, 13:26")
PAGE_B = _match_page("91:89", "22:25, 16:22, 34:17, 19:25", start="2026-12-04T18:30:00+01:00")
#: The page shape the settlement reader captured verbatim on 2026-11-25: no JSON-LD,
#: the site clock line above the final.
PAGE_CLOCK = _match_page("93:107", "15:25, 30:28, 17:27, 31:27", start=None, clock="24.11.2026 - 12:00")
PAGE_NO_SPLIT = _match_page("70:60", None)
PAGE_NO_START = "<html><body><div>70:60</div></body></html>"

ROW_A = ("panathinaikos-mykonos", "OvSdvFVh", "Panathinaikos", "Mykonos", "89:72")
ROW_B = ("olympiakos-pao", "bHSUwbrn", "Olympiakos", "PAO", "91:89")
ROW_C = ("larissa-kolossos", "cCCCCCC1", "Larissa", "Kolossos", "70:65")
PAGE_URL = {row[1]: BASE + f"{row[0]}/{row[1]}/" for row in (ROW_A, ROW_B, ROW_C)}


def _pipeline(tmp_path, fetch, allow_writes=True, budget: int = 5) -> Pipeline:
    store = DuckDBStore(str(tmp_path / "sweep" / "warehouse.duckdb"), persist=True)
    pipeline = Pipeline(
        PipelineConfig(league=LEAGUE.value, date_yyyymmdd="20261206"),
        store,
        fetch=fetch,
        allow_writes=allow_writes,
    )
    pipeline.config.deep_history_event_budget = budget
    pauses: list[float] = []
    pipeline._pause = pauses.append
    pipeline.pauses = pauses  # type: ignore[attr-defined]
    return pipeline


class Pages:
    """A URL -> page map that counts match-page reads and can fail one page."""

    def __init__(self, index: str, pages: dict[str, str]):
        self.index, self.pages = index, pages
        self.reads: list[str] = []

    def __call__(self, url: str) -> str:
        if url == INDEX_URL:
            return self.index
        self.reads.append(url)
        page = self.pages[url]
        if isinstance(page, Exception):
            raise page
        return page


def _games(pipeline: Pipeline) -> dict[str, Game]:
    return {game.game_id: game for game in pipeline.store.list_games(league=LEAGUE)}


def test_results_index_url_reuses_the_verified_fixtures_base():
    assert betexplorer_sweep.results_index_url(LEAGUE) == INDEX_URL
    with pytest.raises(ValueError):
        betexplorer_sweep.results_index_url(League.AUSTRALIA_NBL)  # no registered fixtures path


def test_parse_match_start_prefers_json_ld_and_falls_back_to_the_site_clock_line():
    start, basis = betexplorer_sweep.parse_match_start(PAGE_A)
    assert (start.isoformat(), basis) == ("2026-12-05T15:00:00+01:00", "json_ld_start_date")
    start, basis = betexplorer_sweep.parse_match_start(PAGE_CLOCK)
    assert basis == "site_clock_line"
    assert start == datetime(2026, 11, 24, 12, 0, tzinfo=ZoneInfo("Europe/Paris"))
    for refused in (
        PAGE_NO_START,  # nothing to read a date from
        PAGE_A + PAGE_B,  # two events on one page
        _match_page("86:71", "22:16, 34:16, 17:13, 13:26", start="2026-12-05T15:00:00"),  # no offset
        PAGE_CLOCK + "<div>25.11.2026 - 12:00</div>",  # two clock lines
    ):
        with pytest.raises(ValueError):
            betexplorer_sweep.parse_match_start(refused)


def test_sweep_writes_reconciled_finals_with_the_settlement_route_s_attribution(tmp_path):
    pages = Pages(_index([ROW_A, ROW_B]), {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["bHSUwbrn"]: PAGE_B})
    pipeline = _pipeline(tmp_path, pages)

    first = pipeline._backfill_betexplorer_results_sweep()
    assert first["status"] == "acquired"
    assert (first["index_rows"], first["match_pages_read"], first["events_acquired"]) == (2, 2, 2)
    assert first["skipped_rows"] == [] and first["ledger_dates"] == ["20261204", "20261205"]
    assert pipeline.pauses == [10.0, 10.0]  # one pause before every match-page fetch, the first too

    game = _games(pipeline)["betexplorer:OvSdvFVh"]
    assert game.status is GameStatus.FINAL and game.league is LEAGUE
    assert game.home_team_id == "" and game.away_team_id == ""  # the fixtures lane stores no club ids
    assert (game.home_name, game.away_name) == ("Panathinaikos", "Mykonos")
    assert game.scheduled_utc == "2026-12-05T14:00:00Z"  # the page's own offset, in UTC
    assert game.season == "2026-2027"
    assert game.provider_ids == {"betexplorer": "OvSdvFVh", "betexplorer_slug": "panathinaikos-mykonos"}
    assert game.evidence["kickoff_basis"] == "json_ld_start_date"
    assert game.evidence["source_permission"] == "unresolved" and game.evidence["name_join"] == "not used"
    actual = game.actual
    assert actual is not None and actual.reconciles()[0]
    assert actual.period_kind is PeriodKind.QUARTERS
    assert (actual.home_final, actual.away_final) == (86.0, 71.0)
    assert list(actual.home_quarters) == [22.0, 34.0, 17.0, 13.0] and actual.overtime_periods == 0
    assert actual.source == betexplorer_results.SOURCE  # indistinguishable from a settled final

    # Second run: both rows are cursor-marked, so not one page is read.
    pages.reads.clear()
    second = pipeline._backfill_betexplorer_results_sweep()
    assert second["processed_before_run"] == 2 and second["match_pages_read"] == 0
    assert second["events_acquired"] == 0 and pages.reads == []
    assert pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE).coverage == {
        "processed_match_ids": ["OvSdvFVh", "bHSUwbrn"]
    }


def test_the_site_clock_line_dates_a_page_in_the_site_zone(tmp_path):
    pages = Pages(_index([ROW_C]), {PAGE_URL["cCCCCCC1"]: PAGE_CLOCK})
    pipeline = _pipeline(tmp_path, pages)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["events_acquired"] == 1
    game = _games(pipeline)["betexplorer:cCCCCCC1"]
    assert game.scheduled_utc == "2026-11-24T11:00:00Z"  # 12:00 Europe/Paris on 2026-11-24 is UTC+1
    assert game.evidence["kickoff_basis"] == "site_clock_line"
    assert game.evidence["tip_timezone_assumed"] == "Europe/Paris"
    assert game.actual.overtime_periods == 0 and game.actual.reconciles()[0]


def test_a_reconciled_final_already_in_the_store_is_not_read_at_all(tmp_path):
    """A final the settlement route already wrote (cursor knows nothing of it) costs no page read."""
    final = Game(
        game_id="betexplorer:bHSUwbrn",
        league=LEAGUE,
        season="2026-2027",
        home_team_id="",
        away_team_id="",
        home_name="Olympiakos",
        away_name="PAO",
        scheduled_utc="2026-12-04T17:30:00Z",
        status=GameStatus.FINAL,
        provider_ids={"betexplorer": "bHSUwbrn", "betexplorer_slug": "olympiakos-pao"},
        actual=ActualResult(
            period_kind=PeriodKind.QUARTERS,
            home_quarters=[22.0, 16.0, 34.0, 19.0],
            away_quarters=[25.0, 22.0, 17.0, 25.0],
            home_final=91.0,
            away_final=89.0,
            source=betexplorer_results.SOURCE,
        ),
    )
    DuckDBStore(str(tmp_path / "sweep" / "warehouse.duckdb"), persist=True).upsert_game(final)
    pages = Pages(_index([ROW_A, ROW_B]), {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["bHSUwbrn"]: PAGE_B})
    pipeline = _pipeline(tmp_path, pages)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["already_stored"] == 1 and report["events_acquired"] == 1
    assert pages.reads == [PAGE_URL["OvSdvFVh"]]  # the settled final's page was never asked for
    assert _games(pipeline)["betexplorer:bHSUwbrn"].scheduled_utc == "2026-12-04T17:30:00Z"  # untouched


def test_a_stored_fixture_is_settled_in_place_and_never_clobbered(tmp_path):
    store_path = tmp_path / "sweep" / "warehouse.duckdb"
    stored = Game(
        game_id="betexplorer:OvSdvFVh",
        league=LEAGUE,
        season="2026-2027",
        home_team_id="",
        away_team_id="",
        home_name="Panathinaikos Athens",
        away_name="Mykonos",
        scheduled_utc="2026-12-05T14:30:00Z",
        status=GameStatus.SCHEDULED,
        provider_ids={"betexplorer": "OvSdvFVh", "betexplorer_slug": "panathinaikos-mykonos"},
        evidence={"slate_role": "target", "identity": "provider match code from the row href"},
    )
    DuckDBStore(str(store_path), persist=True).upsert_game(stored)
    pages = Pages(_index([ROW_A]), {PAGE_URL["OvSdvFVh"]: PAGE_A})
    pipeline = _pipeline(tmp_path, pages)

    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["events_acquired"] == 1 and report["match_pages_read"] == 1
    settled = _games(pipeline)["betexplorer:OvSdvFVh"]
    # Only status and actual change: the fixtures lane's names, tip time, slug and evidence survive.
    assert settled.status is GameStatus.FINAL and settled.actual.reconciles()[0]
    assert settled.home_name == "Panathinaikos Athens" and settled.scheduled_utc == "2026-12-05T14:30:00Z"
    assert settled.provider_ids == stored.provider_ids
    assert settled.evidence == {**stored.evidence, "history": "betexplorer results index sweep"}
    assert settled.actual.source == betexplorer_results.SOURCE


def test_the_budget_is_paid_per_fetched_page_and_rows_are_retained(tmp_path):
    pages = Pages(_index([ROW_A, ROW_B]), {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["bHSUwbrn"]: PAGE_B})
    pipeline = _pipeline(tmp_path, pages, budget=1)

    first = pipeline._backfill_betexplorer_results_sweep()
    assert first["status"] == "event_budget_exhausted_rows_retained"
    assert (first["match_pages_read"], first["events_acquired"]) == (1, 1)
    second = pipeline._backfill_betexplorer_results_sweep()
    assert second["status"] == "acquired" and second["events_acquired"] == 1 and second["match_pages_read"] == 1
    assert second["processed_before_run"] == 1
    assert set(_games(pipeline)) == {"betexplorer:OvSdvFVh", "betexplorer:bHSUwbrn"}
    assert pages.reads == [PAGE_URL["OvSdvFVh"], PAGE_URL["bHSUwbrn"]]  # each page read once


def test_a_page_without_a_reconcilable_split_is_reported_once_and_cursor_marked(tmp_path):
    pages = Pages(
        _index([ROW_A, ROW_C]), {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["cCCCCCC1"]: PAGE_NO_SPLIT}
    )
    pipeline = _pipeline(tmp_path, pages)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["events_acquired"] == 1 and report["match_pages_read"] == 2
    assert [(row["match_id"], row["status"]) for row in report["skipped_rows"]] == [("cCCCCCC1", "no_split")]
    assert set(_games(pipeline)) == {"betexplorer:OvSdvFVh"}
    pages.reads.clear()
    again = pipeline._backfill_betexplorer_results_sweep()
    assert again["processed_before_run"] == 2 and again["skipped_rows"] == [] and pages.reads == []  # not asked again


def test_a_page_without_a_kickoff_retries_until_a_streak_aborts_the_run(tmp_path):
    rows = [(f"lane-{index}", f"nOSTART{index}", "Home", "Away", "80:70") for index in range(1, 6)]
    pages = Pages(_index(rows), {BASE + f"lane-{index}/nOSTART{index}/": PAGE_NO_START for index in range(1, 6)})
    pipeline = _pipeline(tmp_path, pages, budget=5)

    aborted = pipeline._backfill_betexplorer_results_sweep()
    assert aborted["status"] == "no_start_streak_aborted"
    assert aborted["match_pages_read"] == betexplorer_sweep.MAX_CONSECUTIVE_NO_START
    assert [row["status"] for row in aborted["skipped_rows"]] == ["no_start"] * 3
    assert _games(pipeline) == {}
    # Nothing was cursor-marked, so the next run asks again rather than retiring the index.
    assert pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE).coverage == {
        "processed_match_ids": []
    }
    pages.reads.clear()
    assert pipeline._backfill_betexplorer_results_sweep()["status"] == "no_start_streak_aborted"
    assert len(pages.reads) == betexplorer_sweep.MAX_CONSECUTIVE_NO_START

    # A readable page between two unreadable ones resets the streak.
    pages.pages[BASE + "lane-2/nOSTART2/"] = _match_page("80:70", "20:20, 20:20, 20:15, 20:15")
    pages.pages[BASE + "lane-4/nOSTART4/"] = _match_page("80:70", "20:20, 20:20, 20:15, 20:15")
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["status"] == "acquired" and report["events_acquired"] == 2
    assert [row["match_id"] for row in report["skipped_rows"]] == ["nOSTART1", "nOSTART3", "nOSTART5"]


def test_a_throttled_request_stops_the_run_keeps_its_progress_and_is_asked_again_next_run(tmp_path):
    """429 is the host naming the interval: the run stops there (no further requests),
    what was swept stays, nothing is cursor-marked for the throttled row."""
    rows = [ROW_A, ROW_B, ROW_C]
    pages = Pages(
        _index(rows),
        {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["bHSUwbrn"]: HttpError(429, PAGE_URL["bHSUwbrn"]), PAGE_URL["cCCCCCC1"]: PAGE_A},
    )
    pipeline = _pipeline(tmp_path, pages)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["status"] == "provider_error_progress_kept"
    assert report["events_acquired"] == 1 and report["match_pages_read"] == 2
    assert pages.reads == [PAGE_URL["OvSdvFVh"], PAGE_URL["bHSUwbrn"]]  # the row behind was not asked
    assert set(_games(pipeline)) == {"betexplorer:OvSdvFVh"}
    gap = next(gap for gap in pipeline.gaps if gap.required_field == "aggregator_match_result")
    assert gap.game_id == "betexplorer:bHSUwbrn" and gap.provider == betexplorer_sweep.PROVIDER
    assert gap.reason is CoverageState.PROVIDER_ERROR
    assert pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE).coverage == {
        "processed_match_ids": ["OvSdvFVh"]
    }
    pages.pages[PAGE_URL["bHSUwbrn"]] = PAGE_B
    resumed = pipeline._backfill_betexplorer_results_sweep()
    assert resumed["status"] == "acquired" and resumed["match_pages_read"] == 2  # B, then C behind it
    assert set(_games(pipeline)) == {"betexplorer:OvSdvFVh", "betexplorer:bHSUwbrn", "betexplorer:cCCCCCC1"}


@pytest.mark.parametrize("gone", sorted(betexplorer_sweep.GONE_PAGE_STATUSES))
def test_a_gone_page_or_a_malformed_row_is_permanent_and_never_wedges_the_rows_behind_it(tmp_path, gone):
    """A 404/410 and an identity our own URL builder refuses are permanent: gap, cursor-mark,
    keep sweeping. The repo's FIBA cursor docstring already names the wedge this avoids."""
    odd = ("Bad_Slug", "dDDDDDD1", "PAOK", "Aris", "68:66")
    pages = Pages(
        _index([ROW_A, odd, ROW_C, ROW_B]),
        {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["cCCCCCC1"]: HttpError(gone, PAGE_URL["cCCCCCC1"]), PAGE_URL["bHSUwbrn"]: PAGE_B},
    )
    pipeline = _pipeline(tmp_path, pages)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["status"] == "acquired_with_permanent_skips"
    assert report["permanent_skips"] == 2 and report["events_acquired"] == 2
    assert [(row["match_id"], row["status"]) for row in report["skipped_rows"]] == [
        ("dDDDDDD1", "permanent_refusal"),
        ("cCCCCCC1", "permanent_refusal"),
    ]
    assert set(_games(pipeline)) == {"betexplorer:OvSdvFVh", "betexplorer:bHSUwbrn"}  # ROW_C's page is gone
    assert "Bad_Slug" not in " ".join(pages.reads)  # refused before any request
    gaps = [gap for gap in pipeline.gaps if gap.required_field == "aggregator_match_result"]
    assert [gap.reason for gap in gaps] == [CoverageState.MISSING, CoverageState.MISSING]
    # Next run: the two are cursor-marked, so the dead page is not asked for again.
    pages.reads.clear()
    again = pipeline._backfill_betexplorer_results_sweep()
    assert again["processed_before_run"] == 4 and again["match_pages_read"] == 0 and pages.reads == []


def test_a_blocked_page_stops_the_run_instead_of_retiring_rows(tmp_path):
    """403 is raised without retry like a 404, but it is a block, not a dead page: stop."""
    assert 403 not in betexplorer_sweep.GONE_PAGE_STATUSES
    pages = Pages(
        _index([ROW_A, ROW_C, ROW_B]),
        {PAGE_URL["OvSdvFVh"]: PAGE_A, PAGE_URL["cCCCCCC1"]: HttpError(403, PAGE_URL["cCCCCCC1"]), PAGE_URL["bHSUwbrn"]: PAGE_B},
    )
    pipeline = _pipeline(tmp_path, pages)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["status"] == "provider_error_progress_kept" and report["permanent_skips"] == 0
    assert pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE).coverage == {
        "processed_match_ids": ["OvSdvFVh"]
    }


def test_an_index_with_no_readable_row_is_a_provider_error_not_a_quiet_success(tmp_path):
    for blocked in ("<html><body>Please enable JavaScript.</body></html>", "<table><tr><td>Round 12</td></tr></table>"):
        pipeline = _pipeline(tmp_path, lambda _url, page=blocked: page)
        report = pipeline._backfill_betexplorer_results_sweep()
        assert report["status"] == "provider_error" and report["match_pages_read"] == 0
        gap = next(gap for gap in pipeline.gaps if gap.required_field == "betexplorer_results_index")
        assert "index yielded no match rows" in gap.detail and "rows=" in gap.detail
        assert pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE) is None


def test_an_unreadable_index_is_a_provider_error_with_no_cursor(tmp_path):
    def fetch(_url: str) -> str:
        raise HttpError(500, INDEX_URL)

    pipeline = _pipeline(tmp_path, fetch)
    report = pipeline._backfill_betexplorer_results_sweep()
    assert report["status"] == "provider_error" and report["match_pages_read"] == 0
    assert pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE) is None
    assert next(gap for gap in pipeline.gaps if gap.required_field == "betexplorer_results_index")


def test_a_dry_run_or_a_zero_budget_never_touches_the_host_or_the_cursor(tmp_path):
    calls: list[str] = []
    pipeline = _pipeline(tmp_path, lambda url: calls.append(url) or "", allow_writes=False)
    assert pipeline._backfill_betexplorer_results_sweep()["status"] == "disabled_canonical_write_required"
    assert calls == [] and pipeline.store.get_provider_health(betexplorer_sweep.PROVIDER, LEAGUE) is None
    writable = _pipeline(tmp_path, lambda url: calls.append(url) or "", budget=0)
    assert writable._backfill_betexplorer_results_sweep()["status"] == "disabled"
    assert calls == []


@pytest.mark.parametrize("league", sorted(AGGREGATOR_MATCH_LEAGUES, key=lambda value: value.value))
def test_the_aggregator_match_lanes_reach_the_sweep_arm_and_no_other_lane_does(tmp_path, league):
    assert AGGREGATOR_MATCH_LEAGUES == {
        League.GREECE_BASKET_LEAGUE,
        League.CHINA_WCBA_W,
        League.AUSTRALIA_WNBL_W,
    }
    pipeline = Pipeline(
        PipelineConfig(league=league.value, date_yyyymmdd="20261206"),
        DuckDBStore(str(tmp_path / league.value / "warehouse.duckdb"), persist=True),
        fetch=lambda _url: "",
        allow_writes=False,
    )
    deep = pipeline.backfill()["backfill"]["deep_history"]
    assert deep["status"] == "disabled_canonical_write_required"  # the sweep arm, not unsupported_league
    for other in (League.LITHUANIA_NKL, League.SOUTH_KOREA_KBL, League.AUSTRALIA_NBL):
        assert other not in AGGREGATOR_MATCH_LEAGUES


def test_sweep_row_refuses_to_invent_anything():
    # A final-only page and an undated page both refuse; the refusal names the row, never a score.
    assert betexplorer_sweep.sweep_row(LEAGUE, "cCCCCCC1", "larissa-kolossos", "Larissa", "Kolossos", lambda _u: PAGE_NO_SPLIT).status == "no_split"
    assert betexplorer_sweep.sweep_row(LEAGUE, "cCCCCCC1", "larissa-kolossos", "Larissa", "Kolossos", lambda _u: PAGE_NO_START).status == "no_start"
    with pytest.raises(ValueError):
        betexplorer_sweep.sweep_row(LEAGUE, "cCCCCCC1", "Bad Slug!", "Larissa", "Kolossos", lambda _u: PAGE_A)


def test_settled_final_recognises_only_a_reconciled_final():
    assert betexplorer_sweep.settled_final(None) is False
    fixture = Game(game_id="g", league=LEAGUE, season="2026", home_team_id="", away_team_id="", home_name="H", away_name="A", scheduled_utc="2026-12-05T14:00:00Z", status=GameStatus.SCHEDULED)
    assert betexplorer_sweep.settled_final(fixture) is False
    totals_only = replace(fixture, status=GameStatus.FINAL, actual=ActualResult(period_kind=PeriodKind.UNKNOWN, home_quarters=[], away_quarters=[], home_final=90.0, away_final=80.0))
    assert betexplorer_sweep.settled_final(totals_only) is False  # a final that cannot count is still swept
