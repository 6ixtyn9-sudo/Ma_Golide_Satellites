"""The cell-evidence ledger and the pending straggler audit.

The ledger exists so a cell's evidence stops shrinking with the pick state's
retention window (about eight slates). These tests pin the four properties the
fix rests on: one leg is counted once however many places hold it, a leg only
the ledger still remembers reaches ``cell_stats``, a card dated before
``LEDGER_START`` sees exactly the prior it was composed under, and a second
``--write`` leaves the file byte-identical. The audit's tests pin the two sides
that matter: yesterday's straggler is reported, today's slate is not.
"""
import json
from datetime import datetime, timezone

import pytest

from scripts.clv_gate_report import card_grades
from scripts.magolide_ticket import (
    LEDGER_START, Rule, cell_ledger_path, format_pending_audit, load_cell_ledger,
    load_pool, merged_cell_ledger, pending_audit, render, walk_forward, write_cell_ledger,
)


def _state(tmp_path, dates, *, home="Home A", away="Away A", price=1.60, p=0.70):
    """A one-league lifecycle state with one frozen full-game moneyline row per date."""
    league = tmp_path / "localdata" / "test_league"
    league.mkdir(parents=True, exist_ok=True)
    state = {"frozen_by_date": {}}
    for date in dates:
        state["frozen_by_date"][date] = {
            f"g{date}": {
                "scheduled_utc": f"{date}T23:30:00Z", "decision_cutoff_utc": f"{date}T21:00:00Z",
                "rows": [{
                    "home": home, "away": away, "market": "moneyline", "period": "full_game",
                    "selection": "home", "line": None, "raw_probability": p, "calibrated_probability": p,
                    "model": "team_history_empirical", "bucket": "ELIGIBLE_CLEAN",
                    "calibration": {"n": 100, "status": "calibrated", "sufficient_for_accas": True},
                    "book": {"book": "DraftKings", "selected_decimal_price": price,
                             "side_prices": {"home": price, "away": 2.10}}}]}}
    (league / "pick_lifecycle_state.json").write_text(json.dumps(state), encoding="utf-8")
    return league


def _card_for(league, date, home="Home A", away="Away A", badge="✅ WIN"):
    (league / f"picks_{date}.txt").write_text(
        "# picks\n"
        f"  [m] {home} vs {away} · KO {date} 01:00 SAST\n"
        "      MONEYLINE full_game -> HOME · p=70.0% (raw 70.0%) @1.60 DraftKings\n"
        f"      bucket=ELIGIBLE_CLEAN · grade={badge} · lifecycle=SETTLED\n", encoding="utf-8")


def _entry(**over):
    """A ledger line for a slate the pool has already forgotten."""
    entry = {"league": "test_league", "date": "2026-12-01", "home": "Home A", "away": "Away A",
             "market": "moneyline", "selection": "home", "line": None, "game": "g2026-12-01",
             "p": 0.70, "p_market": 0.513, "price": 1.60, "grade": 1.0}
    entry.update(over)
    return entry


def test_a_leg_both_places_hold_is_counted_once(tmp_path):
    """The pool always wins the merge, so a shared leg cannot reach cell_stats twice."""
    league = _state(tmp_path, ["2026-12-14", LEDGER_START])
    _card_for(league, "2026-12-14")
    _card_for(league, LEDGER_START)
    localdata = tmp_path / "localdata"
    grades = card_grades(localdata)
    pool, _ = load_pool(localdata, grades, probability="calibrated", rule=Rule())
    entries = merged_cell_ledger(pool, [], grades)
    assert len(entries) == 2  # one per identity, not one per source
    assert write_cell_ledger(localdata, pool, grades) == 2
    assert cell_ledger_path(localdata).exists()
    # The 12-16 card holds the pool's 12-16 leg and the ledger's copy of the same
    # 12-14 leg once each: the 12-14 cell has n=1, never n=2.
    record = walk_forward(pool, Rule(), ledger_legs=load_cell_ledger(localdata))
    stat = record[-1]["stats"][("test_league", "moneyline")]
    assert (stat.n, stat.games) == (1, 1)
    assert record[-1]["ledger_prior"] is True


def test_a_leg_only_the_ledger_holds_still_reaches_cell_stats(tmp_path):
    """The point of the fix: retention forgets the slate, the ledger does not."""
    league = _state(tmp_path, [LEDGER_START])
    _card_for(league, LEDGER_START)
    localdata = tmp_path / "localdata"
    grades = card_grades(localdata)
    pool, _ = load_pool(localdata, grades, probability="calibrated", rule=Rule())
    assert set(pool) == {LEDGER_START}
    record = walk_forward(pool, Rule(), ledger_legs=[_entry()])
    stat = record[-1]["stats"][("test_league", "moneyline")]
    assert (stat.n, stat.games) == (1, 1)
    # The read is the *realised* residual (grade - market), not the claimed p - market.
    assert stat.raw_class_edge_pp == pytest.approx((1.0 - 0.513) * 100.0)


def test_a_card_before_ledger_start_keeps_its_pool_only_prior(tmp_path):
    """Byte-identical history is the guard: pre-LEDGER_START dates never see the ledger."""
    league = _state(tmp_path, [LEDGER_START])
    _card_for(league, LEDGER_START)
    localdata = tmp_path / "localdata"
    pool, _ = load_pool(localdata, card_grades(localdata), probability="calibrated", rule=Rule())
    early = walk_forward({"2026-12-14": pool[LEDGER_START]}, Rule(), ledger_legs=[_entry()] * 5)
    assert early[0]["stats"] == {}
    assert early[0]["ledger_prior"] is False
    # And the evidence line is only printed for a ledger-mode card.
    text = render([walk_forward(pool, Rule(), ledger_legs=[_entry()])[-1]], Rule())
    assert f"cumulative since {LEDGER_START}" in text


def test_two_writes_leave_the_ledger_byte_identical(tmp_path):
    """No timestamps, sorted lines: the second run must not move a byte."""
    league = _state(tmp_path, [LEDGER_START])
    _card_for(league, LEDGER_START)
    localdata = tmp_path / "localdata"
    grades = card_grades(localdata)
    pool, _ = load_pool(localdata, grades, probability="calibrated", rule=Rule())
    write_cell_ledger(localdata, pool, grades)
    first = cell_ledger_path(localdata).read_bytes()
    write_cell_ledger(localdata, pool, grades)
    assert cell_ledger_path(localdata).read_bytes() == first
    assert first.count(b"\n") == 1


def test_a_truncated_or_garbage_line_is_skipped_not_raised(tmp_path, capsys):
    """A killed write loses its last line; the next write rebuilds the same file."""
    league = _state(tmp_path, [LEDGER_START])
    _card_for(league, LEDGER_START)
    localdata = tmp_path / "localdata"
    grades = card_grades(localdata)
    pool, _ = load_pool(localdata, grades, probability="calibrated", rule=Rule())
    write_cell_ledger(localdata, pool, grades)
    good = cell_ledger_path(localdata).read_bytes()
    cell_ledger_path(localdata).write_bytes(good + b'{"league": "test_league", "dat\n')
    assert len(load_cell_ledger(localdata)) == 1
    assert "skipping malformed ledger line" in capsys.readouterr().err
    # An incomplete but valid entry is skipped the same way.
    cell_ledger_path(localdata).write_bytes(good + b'{"league": "test_league"}\n')
    assert len(load_cell_ledger(localdata)) == 1
    assert "skipping incomplete ledger entry" in capsys.readouterr().err
    # Rebuilding from the pool restores the file byte for byte.
    write_cell_ledger(localdata, pool, grades, ledger_entries=load_cell_ledger(localdata))
    assert cell_ledger_path(localdata).read_bytes() == good


def test_a_missing_ledger_is_no_evidence(tmp_path):
    assert load_cell_ledger(tmp_path) == []


def test_pending_audit_reports_the_straggler_and_leaves_today_slate_silent(tmp_path):
    """One stale frozen pick is reported oldest-first; today's pending slate is not."""
    league = tmp_path / "localdata" / "aba_league"
    league.mkdir(parents=True)
    stale = ("# picks\n"
             "  [m] FMP MrBit vs Cedevita Olimpija · KO 2026-12-12 21:00 SAST\n"
             "      MONEYLINE full_game -> HOME · p=57.8% (raw 53.0%) @2.17 average\n"
             "      bucket=ELIGIBLE_CLEAN · price_evidence=AGGREGATE_CONSENSUS_PRICE · acca_eligible=True"
             " · grade=⏳ PENDING · lifecycle=FROZEN · frozen_at=2026-12-12T17:53:15Z\n")
    fresh = ("  [m] Early Game vs Early Game 2 · KO 2026-12-15 02:00 SAST\n"
             "      TOTAL full_game +144.5 -> OVER · p=55.0% (raw 55.0%) @1.90 DraftKings\n"
             "      bucket=ELIGIBLE_CLEAN · grade=⏳ PENDING · lifecycle=DRAFT\n")
    (league / "picks_2026-12-12.txt").write_text(stale, encoding="utf-8")
    (league / "picks_2026-12-15.txt").write_text("# picks\n" + fresh, encoding="utf-8")
    # A header with no parseable KO time degrades to "not aged", never a crash.
    notip = ("  [m] No Clock vs No Clock 2 · KO sometime\n"
             "      SPREAD full_game -3.5 -> HOME · p=55.0% (raw 55.0%) @1.90 DraftKings\n"
             "      bucket=ELIGIBLE_CLEAN · grade=⏳ PENDING · lifecycle=DRAFT\n")
    (league / "picks_2026-12-14.txt").write_text("# picks\n" + notip, encoding="utf-8")
    now = datetime(2026, 12, 15, 16, 2, tzinfo=timezone.utc)
    report = pending_audit(tmp_path / "localdata", max_age_hours=36.0, now=now)
    assert [leg["league"] for leg in report["stale"]] == ["aba_league"]
    assert report["stale"][0]["home"] == "FMP MrBit" and report["stale"][0]["lifecycle"] == "FROZEN"
    assert report["stale"][0]["age_hours"] == pytest.approx(69.03, abs=0.05)  # 21:00 SAST = 19:00 UTC
    assert report["fresh"] == 1 and report["no_tip"] == 1
    text = format_pending_audit(report)
    assert "total: 1 stale of 2 pending · 1 within 36h · 1 with no tip time" in text
    assert "needs a human decision" in text
    # Raising the threshold past the leg's age moves it into the fresh count.
    report = pending_audit(tmp_path / "localdata", max_age_hours=100.0, now=now)
    assert report["stale"] == [] and report["fresh"] == 2


def test_pending_audit_ignores_settled_and_ineligible_rows(tmp_path):
    """Only ELIGIBLE_CLEAN and still-pending rows are candidates at all."""
    league = tmp_path / "localdata" / "nba"
    league.mkdir(parents=True)
    (league / "picks_2026-12-10.txt").write_text(
        "# picks\n"
        "  [m] Settled vs Settled 2 · KO 2026-12-10 01:00 SAST\n"
        "      MONEYLINE full_game -> HOME · p=60.0% (raw 60.0%) @1.70 DraftKings\n"
        "      bucket=ELIGIBLE_CLEAN · grade=✅ WIN · lifecycle=SETTLED\n"
        "  [m] Watchlist vs Watchlist 2 · KO 2026-12-10 02:00 SAST\n"
        "      MONEYLINE full_game -> HOME · p=40.0% (raw 40.0%) @3.00 DraftKings\n"
        "      bucket=WATCHLIST_NO_ODDS · grade=⏳ PENDING · lifecycle=FROZEN\n", encoding="utf-8")
    report = pending_audit(tmp_path / "localdata", now=datetime(2026, 12, 15, tzinfo=timezone.utc))
    assert report["stale"] == [] and report["fresh"] == 0 and report["no_tip"] == 0


def test_a_ledger_only_leg_takes_its_grade_from_its_card(tmp_path):
    """A leg graded after its ledger line was written is not stranded ungraded.

    The pool rotates a slate away long before its card does, so a leg can enter
    the ledger with no grade and be settled afterwards. ``cell_stats`` counts
    graded legs only: if the merge did not refresh that grade from the cards,
    the ledger would hold evidence it could never use.
    """
    league = _state(tmp_path, [LEDGER_START])
    _card_for(league, LEDGER_START)
    # A slate the pool no longer holds, graded on its own lane card.
    _card_for(league, "2026-12-01", home="Old Home", away="Old Away", badge="✅ WIN")
    localdata = tmp_path / "localdata"
    grades = card_grades(localdata)
    pool, _ = load_pool(localdata, grades, probability="calibrated", rule=Rule())
    assert set(pool) == {LEDGER_START}
    entry = _entry(date="2026-12-01", home="Old Home", away="Old Away",
                   game="g2026-12-01", grade=None)
    merged = merged_cell_ledger(pool, [entry], grades)
    ours = [item for item in merged if item["date"] == "2026-12-01"]
    assert len(ours) == 1 and ours[0]["grade"] == 1.0
    # And the refreshed grade is what makes the leg countable at all.
    record = walk_forward(pool, Rule(), ledger_legs=merged)
    assert record[-1]["stats"][("test_league", "moneyline")].n == 1
    # An identity no card answers for keeps whatever the ledger recorded.
    stranger = _entry(date="2026-11-20", home="Stranger", away="Stranger 2", grade=None)
    kept = [item for item in merged_cell_ledger(pool, [stranger], grades) if item["date"] == "2026-11-20"]
    assert len(kept) == 1 and kept[0]["grade"] is None
