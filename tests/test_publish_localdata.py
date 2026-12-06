from __future__ import annotations

import json
from pathlib import Path

import pytest

from ingestion.league_registry import SPECS
from scripts.publish_localdata import (
    STATE_KEYS,
    _card_grade_entries,
    allowed_lifecycle_recovery_file,
    allowed_operator_file,
    merge_downloaded_localdata,
)


def artifact_file(tmp_path: Path, artifact: str, state: str, name: str, content: bytes):
    path = tmp_path / "artifacts" / artifact / "localdata" / state / name
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(content)
    return path


def test_merge_publishes_only_operator_files_and_retains_history(tmp_path):
    artifact_file(tmp_path, "nba-artifact", "nba", "picks_today.json", b"today\n")
    artifact_file(tmp_path, "nba-artifact", "nba", "picks_2026-11-12.txt", b"picks\n")
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12_decision.json",
        b"receipt\n",
    )
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12.txt",
        b"frozen-ticket-card\n",
    )
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-13.txt",
        b"hourly-candidate-card\n",
    )
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-14.txt",
        b"hourly-no-bet-card\n",
    )
    artifact_file(tmp_path, "nba-artifact", "nba", "warehouse.duckdb", b"canonical")
    artifact_file(tmp_path, "nba-artifact", "nba", "picks_unapproved.json", b"unexpected")
    artifact_file(tmp_path, "cba-artifact", "cba", "picks_today.json", b"cba\n")
    artifact_file(tmp_path, "wnba-artifact", "wnba", "picks_today.json", b"wnba\n")
    skipped = tmp_path / "artifacts" / "skipped-cba"
    skipped.mkdir(parents=True)
    (skipped / "daily-output.json").write_text("{}")
    repo = tmp_path / "repo"
    historical = repo / "localdata" / "nba" / "picks_2026-11-11.txt"
    historical.parent.mkdir(parents=True)
    historical.write_text("retain me")
    stale_no_bet_card = repo / "localdata" / "nba" / "auto_tickets_2026-11-14.txt"
    stale_no_bet_card.write_text("stale pending candidate\n")

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["copied_count"] == 5
    assert (repo / "localdata" / "nba" / "picks_2026-11-12.txt").read_bytes() == b"picks\n"
    assert (repo / "localdata" / "nba" / "auto_tickets_2026-11-12_decision.json").read_bytes() == b"receipt\n"
    assert (repo / "localdata" / "nba" / "auto_tickets_2026-11-12.txt").read_bytes() == b"frozen-ticket-card\n"
    # A pre-cutoff card is a mutable published preview, not a receipt or date lock.
    assert (repo / "localdata" / "nba" / "auto_tickets_2026-11-13.txt").read_bytes() == b"hourly-candidate-card\n"
    assert not (repo / "localdata" / "nba" / "auto_tickets_2026-11-13_decision.json").exists()
    # The terminal state is inline in auto_tickets_state.json; the dated card
    # remains the only per-date no-bet publication.
    assert (repo / "localdata" / "nba" / "auto_tickets_2026-11-14.txt").read_bytes() == b"hourly-no-bet-card\n"
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12.txt",
        b"later-settlement-rewrite\n",
    )
    settled = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert settled["copied"] == ["localdata/nba/auto_tickets_2026-11-12.txt"]
    assert (repo / "localdata" / "nba" / "auto_tickets_2026-11-12.txt").read_bytes() == b"later-settlement-rewrite\n"
    for state in ("nba", "cba", "wnba"):
        assert not (repo / "localdata" / state / "picks_today.json").exists()
    assert historical.read_text() == "retain me"
    assert not (repo / "localdata" / "nba" / "warehouse.duckdb").exists()
    assert not (repo / "localdata" / "nba" / "picks_unapproved.json").exists()


def test_publisher_never_republishes_a_stale_compact_pick_marker(tmp_path):
    day = "2026-11-18"
    artifact_file(
        tmp_path,
        "stale-nba-artifact",
        "nba",
        f"picks_{day}.txt",
        (
            "Ma Golide compact pick lifecycle marker\n"
            "league_state=nba\n"
            f"target_date={day}\n"
            "full_forecast_board=Actions artifact and GitHub Release archive\n"
            "detailed_card_sha256=" + "a" * 64 + "\n"
        ).encode(),
    )
    repo = tmp_path / "repo"
    card = repo / "localdata" / "nba" / f"picks_{day}.txt"
    card.parent.mkdir(parents=True)
    card.write_text("Ma Golide Picks — NBA 2026-11-18\nreadable card\n")

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["status"] == "no_changes"
    assert report["compact_pick_markers_skipped"] == [f"localdata/nba/picks_{day}.txt"]
    assert card.read_text() == "Ma Golide Picks — NBA 2026-11-18\nreadable card\n"


def test_publisher_unions_aba_history_receipts_and_rejects_count_conflicts(tmp_path):
    receipt = {
        "season_end_year": 2026,
        "calendar_final_count": 185,
        "reconciled_final_count": 183,
        "administrative_disposition_count": 2,
        "not_applicable_rows": 0,
        "blocking_gap_count": 0,
        "status": "calendar_terminal_count_reconciled",
        "source": "aba_liga",
        "evidence": "ROUTE_CONTRACT_REFERENCED",
        "completed_at_utc": "2026-11-20T13:40:00Z",
    }

    def payload(entry):
        return json.dumps(
            {
                "schema_version": "magolide.aba_history_receipts",
                "league": "ABA_LEAGUE",
                "provider": "aba_liga",
                "receipts": {str(entry["season_end_year"]): entry},
            }
        ).encode()

    artifact_file(
        tmp_path, "aba-artifact", "aba_league", "history_receipts.json", payload(receipt)
    )
    # This exact file name is ABA-only, even though the publisher scans all
    # registered state directories.
    artifact_file(tmp_path, "cba-artifact", "cba", "history_receipts.json", payload(receipt))

    repo = tmp_path / "repo"
    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    destination = repo / "localdata" / "aba_league" / "history_receipts.json"
    assert first["copied"] == ["localdata/aba_league/history_receipts.json"]
    assert not (repo / "localdata" / "cba" / "history_receipts.json").exists()
    assert json.loads(destination.read_text())["receipts"] == {"2026": receipt}

    artifact_file(
        tmp_path,
        "aba-artifact",
        "aba_league",
        "history_receipts.json",
        payload({**receipt, "completed_at_utc": "2026-11-20T14:00:00Z"}),
    )
    repeated = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert repeated["unchanged"] == ["localdata/aba_league/history_receipts.json"]
    assert json.loads(destination.read_text())["receipts"] == {"2026": receipt}

    artifact_file(
        tmp_path,
        "aba-artifact",
        "aba_league",
        "history_receipts.json",
        payload({**receipt, "calendar_final_count": 186, "reconciled_final_count": 184}),
    )
    with pytest.raises(ValueError, match="ABA history receipt conflicts"):
        merge_downloaded_localdata(tmp_path / "artifacts", repo)


def test_publisher_does_not_regress_settled_pick_or_ticket_card_to_pending(tmp_path):
    artifact_file(
        tmp_path,
        "stale-nba-artifact",
        "nba",
        "picks_2026-11-18.txt",
        "bucket=CAUTION · grade=⏳ PENDING\n".encode(),
    )
    artifact_file(
        tmp_path,
        "stale-nba-artifact",
        "nba",
        "auto_tickets_2026-11-18.txt",
        "[⏳ PENDING] shadow\n".encode(),
    )
    repo = tmp_path / "repo"
    state = repo / "localdata" / "nba"
    state.mkdir(parents=True)
    settled_pick = state / "picks_2026-11-18.txt"
    settled_pick.write_text("grade=❌ LOSS · lifecycle=SETTLED_UNFROZEN\n")
    settled_ticket = state / "auto_tickets_2026-11-18.txt"
    settled_ticket.write_text("[✅ WIN] settled shadow\n")

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["status"] == "no_changes"
    assert report["settled_card_regressions_skipped"] == [
        "localdata/nba/auto_tickets_2026-11-18.txt",
        "localdata/nba/picks_2026-11-18.txt",
    ]
    assert "LOSS" in settled_pick.read_text()
    assert "WIN" in settled_ticket.read_text()


def test_publisher_accepts_progressive_settlement_with_a_late_pending_card_line(tmp_path):
    artifact_file(
        tmp_path,
        "newer-nba-artifact",
        "nba",
        "auto_tickets_2026-11-18.txt",
        (
            "[PAPER 3-LEG ACCA #1] · ❌ LOSS\n"
            "Early game · ✅ WIN\n"
            "Middle game · ❌ LOSS\n"
            "Late game · ⏳ PENDING\n"
        ).encode(),
    )
    repo = tmp_path / "repo"
    card = repo / "localdata" / "nba" / "auto_tickets_2026-11-18.txt"
    card.parent.mkdir(parents=True)
    card.write_text(
        "[PAPER 3-LEG ACCA #1] · ⏳ PENDING\n"
        "Early game · ✅ WIN\n"
        "Middle game · ⏳ PENDING\n"
        "Late game · ⏳ PENDING\n"
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["settled_card_regressions_skipped"] == []
    assert report["copied"] == ["localdata/nba/auto_tickets_2026-11-18.txt"]
    assert card.read_text() == (
        "[PAPER 3-LEG ACCA #1] · ❌ LOSS\n"
        "Early game · ✅ WIN\n"
        "Middle game · ❌ LOSS\n"
        "Late game · ⏳ PENDING\n"
    )


def test_publisher_rejects_a_same_line_settlement_downgrade_despite_other_progress(tmp_path):
    artifact_file(
        tmp_path,
        "stale-nba-artifact",
        "nba",
        "auto_tickets_2026-11-18.txt",
        (
            "First game · ⏳ PENDING\n"
            "Second game · ❌ LOSS\n"
            "Late game · ✅ WIN\n"
        ).encode(),
    )
    repo = tmp_path / "repo"
    card = repo / "localdata" / "nba" / "auto_tickets_2026-11-18.txt"
    card.parent.mkdir(parents=True)
    original = (
        "First game · ✅ WIN\n"
        "Second game · ❌ LOSS\n"
        "Late game · ⏳ PENDING\n"
    )
    card.write_text(original)

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["settled_card_regressions_skipped"] == [
        "localdata/nba/auto_tickets_2026-11-18.txt"
    ]
    assert card.read_text() == original


def test_publisher_state_keys_follow_the_central_registry_and_publish_expansion_lanes(tmp_path):
    assert STATE_KEYS == {spec.state_key for spec in SPECS}
    artifact_file(
        tmp_path,
        "acb-artifact",
        "spain_acb",
        "picks_2026-11-18.txt",
        b"expansion draft\n",
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")

    assert report["copied"] == ["localdata/spain_acb/picks_2026-11-18.txt"]
    assert report["skipped_states"] == []


def test_publisher_reports_unknown_state_directories_without_publishing_them(tmp_path):
    artifact_file(tmp_path, "unknown-artifact", "unregistered_league", "picks_2026-11-18.txt", b"x\n")

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")

    assert report["status"] == "no_changes"
    assert report["skipped_states"] == [
        (tmp_path / "artifacts" / "unknown-artifact" / "localdata" / "unregistered_league").resolve().as_posix()
    ]
    assert not (tmp_path / "repo" / "localdata" / "unregistered_league").exists()


def test_publisher_keeps_structured_pick_json_artifact_only_globally(tmp_path):
    dated_json_name = "picks_2026-11-18.json"
    lifecycle_name = "picks_2026-11-18_lifecycle.json"
    retired_freeze_name = "pick_freeze_2026-11-18_0123456789abcdef.json"

    def lifecycle_state(rows):
        return json.dumps(
            {
                "schema_version": "magolide.pick_lifecycle_state",
                "league": "NBA",
                "pending_frozen_games": [["game-1", "2026-11-18T20:00:00Z"]],
                "dated_reports": {"2026-11-18": {"frozen_fixtures": 1}},
                "frozen_by_date": {
                    "2026-11-18": {
                        "game-1": {
                            "schema_version": "magolide.pick_freeze",
                            "target_date": "2026-11-18",
                            "league": "NBA",
                            "game_id": "game-1",
                            "rows": rows,
                        }
                    }
                },
            }
        ).encode()

    for state in ("nba", "ncaa_w"):
        artifact_file(tmp_path, f"{state}-artifact", state, lifecycle_name, b"detailed lifecycle\n")
    artifact_file(tmp_path, "nba-artifact", "nba", dated_json_name, b"draft one\n")
    artifact_file(tmp_path, "nba-artifact", "nba", "picks_2026-11-18.txt", b"draft one\n")
    artifact_file(
        tmp_path, "nba-artifact", "nba", "pick_lifecycle_state.json", lifecycle_state([{"id": 1}])
    )
    artifact_file(tmp_path, "nba-artifact", "nba", retired_freeze_name, b"retired sidecar\n")

    repo = tmp_path / "repo"
    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert first["copied_count"] == 2
    assert not allowed_operator_file(dated_json_name)
    assert not allowed_operator_file(lifecycle_name)
    assert not allowed_operator_file(retired_freeze_name)
    assert not allowed_lifecycle_recovery_file(dated_json_name)
    assert not allowed_lifecycle_recovery_file(lifecycle_name)
    assert not allowed_lifecycle_recovery_file(retired_freeze_name)
    for state in ("nba", "ncaa_w"):
        assert not (repo / "localdata" / state / lifecycle_name).exists()
    destination = repo / "localdata" / "nba"
    assert not (destination / dated_json_name).exists()
    assert not (destination / retired_freeze_name).exists()
    assert (destination / "picks_2026-11-18.txt").read_bytes() == b"draft one\n"
    persisted = json.loads((destination / "pick_lifecycle_state.json").read_text())
    assert persisted["frozen_by_date"]["2026-11-18"]["game-1"]["rows"] == [{"id": 1}]

    artifact_file(tmp_path, "nba-artifact", "nba", dated_json_name, b"draft two\n")
    artifact_file(tmp_path, "nba-artifact", "nba", "picks_2026-11-18.txt", b"draft two\n")
    second = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert second["copied"] == ["localdata/nba/picks_2026-11-18.txt"]
    assert not (destination / dated_json_name).exists()
    assert (destination / "picks_2026-11-18.txt").read_bytes() == b"draft two\n"

    artifact_file(
        tmp_path, "nba-artifact", "nba", "pick_lifecycle_state.json", lifecycle_state([{"id": 2}])
    )
    with pytest.raises(ValueError, match="immutable inline pick freeze differs"):
        merge_downloaded_localdata(tmp_path / "artifacts", repo)


def test_publisher_compacts_frozen_fixture_and_ticket_evidence_without_changing_identity(tmp_path):
    full_row = {
        "forecast_id": "forecast-1",
        "pick_id": "pick-1",
        "game_id": "game-1",
        "league": "NBA",
        "date": "2026-11-18",
        "scheduled_utc": "2026-11-18T20:00:00Z",
        "home": "Home",
        "away": "Away",
        "market": "moneyline",
        "period": "full_game",
        "selection": "home",
        "line": None,
        "raw_probability": 0.64,
        "calibrated_probability": 0.62,
        "push_probability": 0.0,
        "model": "team_history_empirical",
        "model_version": "model-v1",
        "role": "champion",
        "bucket": "ELIGIBLE_CLEAN",
        "price_evidence": "NAMED_BOOKMAKER_PRICE",
        "paper_only": True,
        "alternative_probabilities": {"away": 0.36},
        "explanation": {"very_large": "x" * 10_000},
        "team_history": {"rows": list(range(100))},
        "context": {"verbose": True},
        "calibration": {
            "status": "calibrated",
            "n": 40,
            "minimum_samples": 30,
            "sufficient_for_accas": True,
            "verbose": "x" * 1_000,
        },
        "eligibility": {"acca_eligible": True, "reasons": [], "verbose": "x" * 1_000},
        "prediction": {"provider": "espn", "observed_utc": "2026-11-18T18:00:00Z"},
        "book": {
            "provider": "theoddsapi",
            "book": "DraftKings",
            "observed_utc": "2026-11-18T18:00:00Z",
            "selected_decimal_price": 1.8,
            "selected_opposite_decimal_price": 2.1,
            "side_prices": {"home": 1.8, "away": 2.1},
            "early_observed_utc": "2026-11-18T08:00:00Z",
            "early_line": None,
            "early_side_prices": {"home": 1.85, "away": 2.05},
            "price_provenance": "named_book",
            "source_permission": "unresolved",
            "operational_validation": "unverified",
            "verbose": "x" * 1_000,
        },
        "clv_p_market": 0.538,
        "clv_pp": 8.2,
        "clv_overround_pp": 4.1,
        "clv_quote_age_h": 2.0,
        "clv_early_pp": 7.4,
        "price_move_pp": 0.8,
        "paper_roi_band": {
            "market": "moneyline",
            "period": "full_game",
            "historical_pick_count": 18,
            "observed_roi": 0.12,
            "adjusted_roi": 0.08,
            "qualifies": True,
            "verbose": "x" * 1_000,
        },
    }
    lifecycle = {
        "schema_version": "magolide.pick_lifecycle_state",
        "league": "NBA",
        "pending_frozen_games": [["game-1", "2026-11-18T20:00:00Z"]],
        "dated_reports": {"2026-11-18": {"frozen_fixtures": 1}},
        "frozen_by_date": {
            "2026-11-18": {
                "game-1": {
                    "schema_version": "magolide.pick_freeze",
                    "target_date": "2026-11-18",
                    "league": "NBA",
                    "game_id": "game-1",
                    "scheduled_utc": "2026-11-18T20:00:00Z",
                    "decision_cutoff_utc": "2026-11-18T19:00:00Z",
                    "frozen_at": "2026-11-18T19:00:00Z",
                    "rows": [full_row],
                }
            }
        },
    }
    receipt = {
        "schema_version": "magolide.paper_ticket_receipt",
        "date": "2026-11-18",
        "league": "NBA",
        "decision_id": "decision-1",
        "status": "frozen",
        "paper_only": True,
        "captured_at": "2026-11-18T19:00:00Z",
        "frozen_at": "2026-11-18T19:00:00Z",
        "stake_units_per_acca": 1.0,
        "stake_units_per_position": 1.0,
        "accas": [
            {
                "ticket_id": "ticket-1",
                "ticket_type": "acca",
                "publication_index": 1,
                "leg_count": 1,
                "combined_decimal_odds": 1.8,
                "stake_units": 1.0,
                "estimated_joint_win_probability": 0.62,
                "paper_only": True,
                "legs": [full_row],
                "individual_pick_filter": {
                    "status": "qualified",
                    "candidate_pick_count": 20,
                    "qualifying_pick_count": 1,
                    "qualifying_band_count": 1,
                    "historical_unique_pick_count": 40,
                    "candidate_band_details": {
                        "forecast-1": full_row["paper_roi_band"],
                        "other": {"verbose": "x" * 1_000},
                    },
                    "bands": [{"verbose": "x" * 1_000}],
                },
            }
        ],
        "singles": [],
    }
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "pick_lifecycle_state.json",
        json.dumps(lifecycle).encode(),
    )
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-18_decision.json",
        json.dumps(receipt).encode(),
    )

    repo = tmp_path / "repo"
    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    state = json.loads((repo / "localdata/nba/pick_lifecycle_state.json").read_text())
    compact_row = state["frozen_by_date"]["2026-11-18"]["game-1"]["rows"][0]
    assert compact_row["evidence_schema"] == "magolide.frozen_forecast_evidence.v1"
    assert compact_row["book"]["selected_decimal_price"] == 1.8
    assert compact_row["book"]["side_prices"] == {"home": 1.8, "away": 2.1}
    assert compact_row["book"]["source_permission"] == "unresolved"
    assert compact_row["book"]["early_side_prices"] == {"home": 1.85, "away": 2.05}
    assert compact_row["book"]["early_observed_utc"] == "2026-11-18T08:00:00Z"
    assert compact_row["clv_early_pp"] == 7.4
    assert compact_row["price_move_pp"] == 0.8
    assert compact_row["calibration"] == {
        "status": "calibrated", "n": 40, "minimum_samples": 30, "sufficient_for_accas": True,
    }
    assert compact_row["eligibility"] == {"acca_eligible": True, "reasons": []}
    assert "explanation" not in compact_row
    assert "team_history" not in compact_row
    assert len(json.dumps(compact_row)) < len(json.dumps(full_row)) / 3
    # The normal operator can still rebuild a gradeable forecast from the
    # compact inline evidence restored from Git on a later run.
    from forecasting.operator import _forecast_from_row

    restored_forecast = _forecast_from_row(compact_row)
    assert restored_forecast.selection == "home"
    assert restored_forecast.book is not None
    assert restored_forecast.book.price_for("home") == 1.8

    compact_receipt = json.loads(
        (repo / "localdata/nba/auto_tickets_2026-11-18_decision.json").read_text()
    )
    compact_position = compact_receipt["accas"][0]
    assert "bands" not in compact_position["individual_pick_filter"]
    assert set(compact_position["individual_pick_filter"]["candidate_band_details"]) == {"forecast-1"}
    assert "explanation" not in compact_position["legs"][0]

    # A later full artifact is semantically the same immutable receipt/freeze,
    # so the compact Git form is accepted without a conflict.
    repeated = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert repeated["status"] == "no_changes"
    assert first["copied_count"] == 2


def test_interrupted_lane_artifact_can_publish_only_durable_pick_lifecycle_evidence(tmp_path):
    artifact = "MaGolide-lifecycle-nba-run"
    dated_json_name = "picks_2026-11-18.json"
    retired_freeze_name = "pick_freeze_2026-11-18_0123456789abcdef.json"
    artifact_file(tmp_path, artifact, "nba", dated_json_name, b"raw draft\n")
    artifact_file(tmp_path, artifact, "nba", "picks_2026-11-18.txt", b"draft card\n")
    artifact_file(tmp_path, artifact, "nba", retired_freeze_name, b"retired sidecar\n")
    lifecycle_state = json.dumps(
        {
            "schema_version": "magolide.pick_lifecycle_state",
            "league": "NBA",
            "pending_frozen_games": [],
            "dated_reports": {},
            "frozen_by_date": {},
        }
    ).encode()
    artifact_file(tmp_path, artifact, "nba", "pick_lifecycle_state.json", lifecycle_state)
    artifact_file(
        tmp_path,
        artifact,
        "nba",
        "auto_tickets_2026-11-18_decision.json",
        b"must-not-publish\n",
    )
    artifact_file(
        tmp_path,
        artifact,
        "nba",
        "auto_tickets_2026-11-18.txt",
        b"must-not-publish\n",
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")

    destination = tmp_path / "repo" / "localdata" / "nba"
    assert not (destination / dated_json_name).exists()
    assert (destination / "picks_2026-11-18.txt").read_bytes() == b"draft card\n"
    assert not (destination / retired_freeze_name).exists()
    assert (destination / "pick_lifecycle_state.json").read_bytes() == (
        json.dumps(json.loads(lifecycle_state), separators=(",", ":"), sort_keys=True) + "\n"
    ).encode()
    assert not (destination / "auto_tickets_2026-11-18_decision.json").exists()
    assert not (destination / "auto_tickets_2026-11-18.txt").exists()
    assert {Path(path).name for path in report["recovery_files_skipped"]} == {
        dated_json_name,
        retired_freeze_name,
        "auto_tickets_2026-11-18_decision.json",
        "auto_tickets_2026-11-18.txt",
    }
    assert allowed_lifecycle_recovery_file("pick_lifecycle_state.json")
    assert not allowed_lifecycle_recovery_file(retired_freeze_name)
    assert not allowed_lifecycle_recovery_file("auto_tickets_2026-11-18_decision.json")


def test_publisher_rejects_retired_isolated_no_bet_sidecars(tmp_path):
    artifact_file(
        tmp_path,
        "elw-artifact",
        "euroleague_w",
        "auto_tickets_2026-11-18_no_bet.json",
        b"retired-sidecar\n",
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")

    assert report["status"] == "no_changes"
    assert report["copied"] == []


def test_publisher_strips_hourly_telemetry_before_git_publication(tmp_path):
    state = artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_state.json",
        json.dumps(
            {
                "schema_version": "magolide.paper_ticket_state",
                "frozen_by_date": {"2026-11-12": {"final": True, "decision_id": "receipt"}},
                "scans": [{"run_id": "hourly-1", "large": "x" * 100_000}],
                "last_generated_utc": "2026-11-12T18:00:00Z",
            }
        ).encode(),
    )
    performance = artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_performance.json",
        json.dumps(
            {
                "schema_version": "magolide.operator",
                "generated_utc": "2026-11-12T18:00:00Z",
                "history": [{"date": "2026-11-12", "positions": []}],
            }
        ).encode(),
    )

    first = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")
    destination = tmp_path / "repo" / "localdata" / "nba"
    saved_state = json.loads((destination / state.name).read_text())
    saved_performance = json.loads((destination / performance.name).read_text())
    assert first["copied_count"] == 2
    assert saved_state["frozen_by_date"]["2026-11-12"]["decision_id"] == "receipt"
    assert "scans" not in saved_state and "last_generated_utc" not in saved_state
    assert "generated_utc" not in saved_performance

    # A new hourly scan/clock value alone cannot create another Git update.
    state.write_text(
        json.dumps(
            {
                **json.loads(state.read_text()),
                "scans": [{"run_id": "hourly-2", "large": "y" * 100_000}],
                "last_generated_utc": "2026-11-12T19:00:00Z",
            }
        )
    )
    performance.write_text(
        json.dumps(
            {
                **json.loads(performance.read_text()),
                "generated_utc": "2026-11-12T19:00:00Z",
            }
        )
    )
    second = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")
    assert second["status"] == "no_changes"


def test_git_no_bet_decision_blocks_a_stale_cached_ticket_receipt(tmp_path):
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12_decision.json",
        b"stale-ticket\n",
    )
    destination = tmp_path / "repo" / "localdata" / "nba"
    destination.mkdir(parents=True)
    (destination / "auto_tickets_state.json").write_text(
        json.dumps(
            {
                "schema_version": "magolide.paper_ticket_state",
                "frozen_by_date": {"2026-11-12": {"no_bet": True}},
            }
        )
        + "\n"
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")

    assert report["status"] == "no_changes"
    assert report["no_bet_receipts_skipped"] == [
        "localdata/nba/auto_tickets_2026-11-12_decision.json"
    ]
    assert not (destination / "auto_tickets_2026-11-12_decision.json").exists()


def test_immutable_receipt_conflict_aborts_without_overwriting(tmp_path):
    source = artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12_decision.json",
        b"new-ticket\n",
    )
    destination = tmp_path / "repo" / "localdata" / "nba" / source.name
    destination.parent.mkdir(parents=True)
    destination.write_bytes(b"original-frozen-ticket\n")

    with pytest.raises(ValueError, match="immutable ticket receipt differs"):
        merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")
    assert destination.read_bytes() == b"original-frozen-ticket\n"


def test_identical_receipt_is_verified_and_not_rewritten(tmp_path):
    source = artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12_decision.json",
        b"same-receipt\n",
    )
    destination = tmp_path / "repo" / "localdata" / "nba" / source.name
    destination.parent.mkdir(parents=True)
    destination.write_bytes(source.read_bytes())

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")
    assert report["status"] == "no_changes"
    assert report["unchanged_count"] == 1
    assert report["immutable_receipts_verified"] == [
        "localdata/nba/auto_tickets_2026-11-12_decision.json"
    ]


def test_withdrawn_cached_receipt_is_not_republished(tmp_path):
    artifact_file(
        tmp_path,
        "ncaa-m-artifact",
        "ncaa_m",
        "auto_tickets_2026-11-13_decision.json",
        json.dumps({"decision_id": "defective-run"}).encode(),
    )
    localdata = tmp_path / "repo" / "localdata" / "ncaa_m"
    localdata.mkdir(parents=True)
    (localdata / "auto_tickets_state.json").write_text(
        json.dumps(
            {
                "frozen_by_date": {
                    "2026-11-13": {
                        "withdrawn": True,
                        "decision_id": "defective-run",
                    }
                }
            }
        )
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")
    assert report["status"] == "no_changes"
    assert report["withdrawn_receipts_skipped"] == [
        "localdata/ncaa_m/auto_tickets_2026-11-13_decision.json"
    ]
    assert not (localdata / "auto_tickets_2026-11-13_decision.json").exists()


def test_allowlist_is_narrow_and_missing_artifact_directory_is_a_noop(tmp_path):
    expected = {
        "auto_tickets_state.json",
        "auto_tickets_performance.json",
        "auto_tickets_performance.txt",
        "auto_tickets_2026-11-12.txt",
        "auto_tickets_2026-11-12_decision.json",
        "coverage_gap_2026-11-12.json",
    }
    assert all(allowed_operator_file(name) for name in expected)
    assert all(
        allowed_operator_file(name)
        for name in {
            "picks_2026-11-12.txt",
            "pick_lifecycle_state.json",
        }
    )
    assert not allowed_operator_file("picks_2026-11-12.json")
    assert not allowed_operator_file("pick_freeze_2026-11-12_0123456789abcdef.json")
    assert not allowed_operator_file("picks_2026-11-12_lifecycle.json")
    assert not allowed_operator_file("picks_today.json")
    assert not allowed_operator_file("picks_audit_rolling.json")
    assert not allowed_operator_file("picks_audit_2026-11-12.md")
    assert not allowed_operator_file("picks_unapproved.json")
    assert not allowed_operator_file("auto_tickets_2026-11-12.json")
    assert not allowed_operator_file("auto_tickets_2026-11-12_no_bet.json")
    assert not allowed_operator_file("auto_tickets_2026-11-12_preview.txt")
    assert not allowed_operator_file("warehouse.duckdb")
    report = merge_downloaded_localdata(tmp_path / "missing", tmp_path / "repo")
    assert report["status"] == "no_changes"
    assert not (tmp_path / "repo" / "localdata").exists()


def test_preview_sidecar_artifacts_are_ignored_by_the_publisher(tmp_path):
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12_preview.txt",
        b"stale preview sidecar\n",
    )
    artifact_file(
        tmp_path,
        "nba-artifact",
        "nba",
        "auto_tickets_2026-11-12.txt",
        b"current dated card\n",
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", tmp_path / "repo")
    localdata = tmp_path / "repo" / "localdata" / "nba"

    assert report["copied"] == ["localdata/nba/auto_tickets_2026-11-12.txt"]
    assert report["copied_count"] == 1
    assert (localdata / "auto_tickets_2026-11-12.txt").exists()
    assert not (localdata / "auto_tickets_2026-11-12_preview.txt").exists()


def test_cli_reports_json(tmp_path, capsys, monkeypatch):
    artifact_file(tmp_path, "nba-artifact", "nba", "picks_today.json", b"[]\n")
    from scripts.publish_localdata import main

    import sys

    monkeypatch.setattr(
        sys,
        "argv",
        [
            "publish_localdata.py",
            "--artifacts",
            str(tmp_path / "artifacts"),
            "--repo",
            str(tmp_path / "repo"),
        ],
    )
    assert main() == 0
    output = json.loads(capsys.readouterr().out)
    assert output["copied_count"] == 0
    assert not (tmp_path / "repo" / "localdata" / "nba" / "picks_today.json").exists()


def test_publisher_accepts_the_rolling_performance_summary_losing_held_lines(tmp_path):
    """Settling held legs removes their rows; that is not a regression.

    The summary legitimately carries fewer settled lines once the HELD block
    empties, which the dated-card line-count fallback read as a rollback and
    skipped on every run (localdata/ncaa_m/auto_tickets_performance.txt was
    frozen at the pre-regrade state for four days).
    """

    artifact_file(
        tmp_path,
        "fresh-nba-artifact",
        "nba",
        "auto_tickets_performance.txt",
        (
            "RECORD   ✅ WIN 6W / ❌ LOSS 8L (42.9% hit) · ROI +63.3%\n"
            "OPEN     0 held paper positions · 0 awaiting legs in open tickets\n"
            "  2026-11-21  ✅ WIN 1W / ❌ LOSS 2L staked 3.000 returned 4.055 net +1.055\n"
        ).encode(),
    )
    repo = tmp_path / "repo"
    summary = repo / "localdata" / "nba" / "auto_tickets_performance.txt"
    summary.parent.mkdir(parents=True)
    summary.write_text(
        "RECORD   ✅ WIN 4W / ❌ LOSS 6L (40.0% hit) · ROI +24.1%\n"
        "OPEN     2 held paper positions · 3 awaiting games\n"
        "  2026-11-21  ❌ LOSS 1L staked 1.000 returned 0.000 net -1.000\n"
        "HELD (not yet settled; stake counted as committed)\n"
        "  George Mason Patriots vs South Florida Bulls · MONEYLINE full_game -> HOME · ✅ WIN\n"
        "  Cleveland State Vikings vs Kent State Golden Flashes · MONEYLINE full_game -> AWAY · ✅ WIN\n"
        "  Valparaiso Beacons vs Troy Trojans · MONEYLINE full_game -> HOME · ⏳ PENDING\n"
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["settled_card_regressions_skipped"] == []
    assert report["copied"] == ["localdata/nba/auto_tickets_performance.txt"]
    assert "ROI +63.3%" in summary.read_text()


def test_publisher_still_blocks_a_dated_card_reopening_settled_lines(tmp_path):
    artifact_file(
        tmp_path,
        "stale-nba-artifact",
        "nba",
        "picks_2026-11-18.txt",
        "bucket=CAUTION · grade=⏳ PENDING\n".encode(),
    )
    repo = tmp_path / "repo"
    card = repo / "localdata" / "nba" / "picks_2026-11-18.txt"
    card.parent.mkdir(parents=True)
    card.write_text("bucket=CAUTION · grade=❌ LOSS · lifecycle=SETTLED_UNFROZEN\n")

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)

    assert report["settled_card_regressions_skipped"] == ["localdata/nba/picks_2026-11-18.txt"]
    assert "LOSS" in card.read_text()

def _ticket_state_with(*, frozen=None, releases=None):
    state = {
        "base_paper_units": 100.0,
        "frozen_by_date": {},
        "paper_bank_units": 100.0,
        "schema_version": "magolide.paper_ticket_state",
        "stake_units_per_acca": 1.0,
    }
    if frozen is not None:
        state["frozen_by_date"]["2026-11-25"] = frozen
    if releases is not None:
        state["no_bet_releases"] = {"2026-11-25": releases}
    return json.dumps(state, indent=2, sort_keys=True).encode()


_RELEASED_LOCK = {
    "decision_id": "45561930144_ncaa_m_1_attempt_1",
    "reason": "decision_window_missed_before_publication",
    "status": "frozen_no_bet",
    "target_date": "2026-11-25",
}


def test_a_release_survives_an_artifact_cut_before_it(tmp_path):
    """Two runs started before the 2026-11-25 release re-froze the date.

    A lane restores Git state when it starts, so its artifact knows nothing of a
    release merged while it was running. The publisher unions releases forward
    and refuses to let the released decision come back.
    """

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "ncaa_m" / "auto_tickets_state.json"
    destination.parent.mkdir(parents=True)
    destination.write_bytes(
        _ticket_state_with(
            frozen=None,
            releases={"released_at": "2026-11-25T08:12:00Z", "released_lock": _RELEASED_LOCK},
        )
    )
    stale = _ticket_state_with(frozen={**_RELEASED_LOCK, "no_bet": True}, releases=None)
    artifact_file(tmp_path, "ncaa_m-artifact", "ncaa_m", "auto_tickets_state.json", stale)

    merge_downloaded_localdata(tmp_path / "artifacts", repo)

    published = json.loads(destination.read_text())
    assert "2026-11-25" not in published["frozen_by_date"]
    assert published["no_bet_releases"]["2026-11-25"]["released_lock"] == _RELEASED_LOCK


def test_a_later_freeze_for_a_released_date_still_publishes(tmp_path):
    """Releasing one decision must not immunise the date against a new one."""

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "ncaa_m" / "auto_tickets_state.json"
    destination.parent.mkdir(parents=True)
    destination.write_bytes(
        _ticket_state_with(
            frozen=None,
            releases={"released_at": "2026-11-25T08:12:00Z", "released_lock": _RELEASED_LOCK},
        )
    )
    later = {**_RELEASED_LOCK, "decision_id": "45599999999_ncaa_m_1_attempt_1", "no_bet": True}
    artifact_file(
        tmp_path,
        "ncaa_m-artifact",
        "ncaa_m",
        "auto_tickets_state.json",
        _ticket_state_with(frozen=later, releases=None),
    )

    merge_downloaded_localdata(tmp_path / "artifacts", repo)

    published = json.loads(destination.read_text())
    assert published["frozen_by_date"]["2026-11-25"]["decision_id"] == later["decision_id"]


def _euroleague_pick_block(
    *,
    model: str,
    matchup: str,
    ko_local: str,
    selection: str,
    grade: str,
    lifecycle: str,
    frozen_at: str,
    collapsed_observations: int | None = None,
) -> str:
    lines = [
        f"  [{model}/team_history_empirical] {matchup} · KO {ko_local}",
        f"      {selection} · p=59.9% (raw 57.0%) @1.850 BetMGM.us",
        (
            "      bucket=CAUTION · price_evidence=NAMED_BOOKMAKER_PRICE "
            f"· acca_eligible=False · grade={grade} · lifecycle={lifecycle} "
            f"· frozen_at={frozen_at}"
        ),
        "      calibration=provisional n=27 · reasons=insufficient_walk_forward_samples · prediction=history",
    ]
    if collapsed_observations is not None:
        lines.append(
            f"      collapsed_observations={collapsed_observations} "
            "· books_quoted=3: BetMGM.us, Stake.com, bet365.us "
            "· surfaces=provider:history_model, team_history_empirical"
        )
    return "\n".join(lines)


def _euroleague_card_2026_11_24(*, collapsed: bool, late_settled: bool) -> str:
    early = [
        ("Crvena Zvezda vs Virtus Bologna", "2026-11-24 20:00 SAST", "2026-11-24T16:06:52Z"),
        ("Besiktas vs Paris Basketball", "2026-11-24 19:00 SAST", "2026-11-24T15:06:31Z"),
        ("FC Bayern Munich vs Maccabi Tel Aviv", "2026-11-24 21:00 SAST", "2026-11-24T17:25:57Z"),
    ]
    late = [
        ("Valencia Basket vs Panathinaikos", "2026-11-24 21:30 SAST", "2026-11-24T18:24:41Z"),
        ("LDLC ASVEL vs Armani Olimpia Milan", "2026-11-24 21:45 SAST", "2026-11-24T18:24:41Z"),
        ("FC Barcelona vs Fenerbahce", "2026-11-24 22:00 SAST", "2026-11-24T18:24:41Z"),
    ]
    pending_blocks: list[str] = []
    settled_blocks: list[str] = []

    def add_fixture(matchup: str, ko_local: str, frozen_at: str, *, is_settled: bool) -> None:
        target = settled_blocks if is_settled else pending_blocks
        grade = "❌ LOSS" if is_settled else "⏳ PENDING"
        lifecycle = "SETTLED" if is_settled else "FROZEN"
        target.append(
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup=matchup,
                ko_local=ko_local,
                selection="MONEYLINE H1 -> HOME",
                grade=grade,
                lifecycle=lifecycle,
                frozen_at=frozen_at,
            )
        )
        if collapsed:
            target.append(
                _euroleague_pick_block(
                    model="team_history_empirical",
                    matchup=matchup,
                    ko_local=ko_local,
                    selection="MONEYLINE full_game -> HOME",
                    grade=grade,
                    lifecycle=lifecycle,
                    frozen_at=frozen_at,
                    collapsed_observations=6,
                )
            )
        else:
            for model in ("team_history_empirical", "provider:history_model"):
                for _ in range(3):
                    target.append(
                        _euroleague_pick_block(
                            model=model,
                            matchup=matchup,
                            ko_local=ko_local,
                            selection="MONEYLINE full_game -> HOME",
                            grade=grade,
                            lifecycle=lifecycle,
                            frozen_at=frozen_at,
                        )
                    )
        target.append(
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup=matchup,
                ko_local=ko_local,
                selection="HIGHEST QUARTER full_game -> Q1",
                grade=grade,
                lifecycle=lifecycle,
                frozen_at=frozen_at,
            )
        )

    for matchup, ko_local, frozen_at in early:
        add_fixture(matchup, ko_local, frozen_at, is_settled=True)
    for matchup, ko_local, frozen_at in late:
        add_fixture(matchup, ko_local, frozen_at, is_settled=late_settled)

    return "\n".join(
        [
            "Ma Golide Picks — EUROLEAGUE 2026-11-24",
            "=" * 72,
            "IN PROGRESS / AWAITING OFFICIAL RESULT — ARCHIVE ONLY",
            "=" * 72,
            *(pending_blocks or ["  (none)"]),
            "",
            "SETTLED PICKS — ARCHIVE ONLY",
            "=" * 72,
            *(settled_blocks or ["  (none)"]),
            "",
        ]
    )


def test_publisher_accepts_collapsed_all_settled_pick_card_over_uncollapsed_partial(tmp_path):
    """EuroLeague 2026-11-24: 18 collapsed settled bets (48 obs) replace 24+24 uncollapsed lines.

    Before PR #240 the card printed 8 uncollapsed rows per fixture (24 settled
    lines for 3 early games + 24 pending lines for 3 late games). Once PR #240
    collapsed repeated book/model observations into one row per bet and the 3
    late games settled, the new card had 18 settled lines representing 48
    settled observations and 0 pending lines — which a raw line-count check
    falsely rejected (18 < 24).
    """

    uncollapsed_partial = _euroleague_card_2026_11_24(collapsed=False, late_settled=False)
    collapsed_all_settled = _euroleague_card_2026_11_24(collapsed=True, late_settled=True)

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "euroleague" / "picks_2026-11-24.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(uncollapsed_partial, encoding="utf-8")

    artifact_file(
        tmp_path,
        "euroleague-artifact",
        "euroleague",
        "picks_2026-11-24.txt",
        collapsed_all_settled.encode("utf-8"),
    )

    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert first["settled_card_regressions_skipped"] == []
    assert first["copied"] == ["localdata/euroleague/picks_2026-11-24.txt"]
    published = destination.read_text(encoding="utf-8")
    assert "⏳ PENDING" not in published
    assert published.count("lifecycle=SETTLED") == 18

    # Idempotent: a repeat run with nothing new changes no bytes.
    second = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert second["settled_card_regressions_skipped"] == []
    assert second["copied"] == []
    assert second["unchanged"] == ["localdata/euroleague/picks_2026-11-24.txt"]
    assert destination.read_text(encoding="utf-8") == published


def test_publisher_accepts_collapsed_pick_card_with_unchanged_pending_rows(tmp_path):
    """Collapsing multi-surface rows must not block a card that still has pending fixtures."""

    uncollapsed_partial = _euroleague_card_2026_11_24(collapsed=False, late_settled=False)
    collapsed_partial = _euroleague_card_2026_11_24(collapsed=True, late_settled=False)

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "euroleague" / "picks_2026-11-24.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(uncollapsed_partial, encoding="utf-8")

    artifact_file(
        tmp_path,
        "euroleague-artifact",
        "euroleague",
        "picks_2026-11-24.txt",
        collapsed_partial.encode("utf-8"),
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert report["settled_card_regressions_skipped"] == []
    assert report["copied"] == ["localdata/euroleague/picks_2026-11-24.txt"]


def test_publisher_still_blocks_settled_pick_card_regressions_with_collapse(tmp_path):
    """Anti-rollback still rejects stale uncollapsed, downgraded-subject, and truncated cards."""

    collapsed_all_settled = _euroleague_card_2026_11_24(collapsed=True, late_settled=True)
    uncollapsed_partial = _euroleague_card_2026_11_24(collapsed=False, late_settled=False)

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "euroleague" / "picks_2026-11-24.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(collapsed_all_settled, encoding="utf-8")

    # 1. Stale pre-collapse partial card must not overwrite a collapsed settled card.
    artifact_file(
        tmp_path,
        "stale-artifact",
        "euroleague",
        "picks_2026-11-24.txt",
        uncollapsed_partial.encode("utf-8"),
    )
    stale = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert stale["settled_card_regressions_skipped"] == ["localdata/euroleague/picks_2026-11-24.txt"]
    assert destination.read_text(encoding="utf-8") == collapsed_all_settled

    # 2. Truncated collapsed card losing even one settled observation is rejected.
    truncated = collapsed_all_settled.replace("collapsed_observations=6", "collapsed_observations=5", 1)
    artifact_file(
        tmp_path,
        "stale-artifact",
        "euroleague",
        "picks_2026-11-24.txt",
        truncated.encode("utf-8"),
    )
    dropped = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert dropped["settled_card_regressions_skipped"] == [
        "localdata/euroleague/picks_2026-11-24.txt"
    ]
    assert destination.read_text(encoding="utf-8") == collapsed_all_settled

    # 3. Downgrading a settled pick back to PENDING is rejected even if other picks settle.
    current_partial = "\n".join(
        [
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup="Crvena Zvezda vs Virtus Bologna",
                ko_local="2026-11-24 20:00 SAST",
                selection="MONEYLINE full_game -> HOME",
                grade="❌ LOSS",
                lifecycle="SETTLED",
                frozen_at="2026-11-24T16:06:52Z",
                collapsed_observations=6,
            ),
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup="Valencia Basket vs Panathinaikos",
                ko_local="2026-11-24 21:30 SAST",
                selection="MONEYLINE full_game -> HOME",
                grade="⏳ PENDING",
                lifecycle="FROZEN",
                frozen_at="2026-11-24T18:24:41Z",
                collapsed_observations=6,
            ),
        ]
    )
    swapped_regression = "\n".join(
        [
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup="Crvena Zvezda vs Virtus Bologna",
                ko_local="2026-11-24 20:00 SAST",
                selection="MONEYLINE full_game -> HOME",
                grade="⏳ PENDING",
                lifecycle="FROZEN",
                frozen_at="2026-11-24T16:06:52Z",
                collapsed_observations=6,
            ),
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup="Valencia Basket vs Panathinaikos",
                ko_local="2026-11-24 21:30 SAST",
                selection="MONEYLINE full_game -> HOME",
                grade="✅ WIN",
                lifecycle="SETTLED",
                frozen_at="2026-11-24T18:24:41Z",
                collapsed_observations=6,
            ),
            _euroleague_pick_block(
                model="team_history_empirical",
                matchup="FC Barcelona vs Fenerbahce",
                ko_local="2026-11-24 22:00 SAST",
                selection="MONEYLINE full_game -> HOME",
                grade="✅ WIN",
                lifecycle="SETTLED",
                frozen_at="2026-11-24T18:24:41Z",
                collapsed_observations=6,
            ),
        ]
    )
    destination.write_text(current_partial, encoding="utf-8")
    artifact_file(
        tmp_path,
        "stale-artifact",
        "euroleague",
        "picks_2026-11-24.txt",
        swapped_regression.encode("utf-8"),
    )
    regressed = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert regressed["settled_card_regressions_skipped"] == [
        "localdata/euroleague/picks_2026-11-24.txt"
    ]
    assert destination.read_text(encoding="utf-8") == current_partial


def _ncaa_m_ticket_card_2026_11_25(
    *,
    citadel_grade: str,
    miss_state_grade: str,
    utah_state_grade: str,
    acca4_grade: str,
    bank_line: str,
) -> str:
    return "\n".join(
        [
            "MA GOLIDE PAPER TICKETS — NCAA_M 2026-11-25",
            "=" * 72,
            bank_line,
            "",
            "[PAPER 3-LEG ACCA #2] @3.882 — 1.000000 paper units — DraftKings · ❌ LOSS",
            "   The Citadel Bulldogs vs South Carolina Upstate Spartans · TIP-OFF 2026-11-26 02:00 SAST",
            f"      MONEYLINE full_game -> HOME @1.556 · ML 69.1% · ELIGIBLE_CLEAN · {citadel_grade}",
            "",
            "[PAPER 3-LEG ACCA #3] @3.923 — 1.000000 paper units — DraftKings · ❌ LOSS",
            "   Mississippi State Bulldogs vs Wake Forest Demon Deacons · TIP-OFF 2026-11-26 02:30 SAST",
            f"      MONEYLINE full_game -> HOME @1.556 · ML 69.1% · ELIGIBLE_CLEAN · {miss_state_grade}",
            "",
            f"[PAPER 3-LEG ACCA #4] @5.018 — 1.000000 paper units — DraftKings · {acca4_grade}",
            "   Detroit Mercy Titans vs Northern Colorado Bears · TIP-OFF 2026-11-25 22:00 SAST",
            "      MONEYLINE full_game -> AWAY @1.444 · ML 68.3% · ELIGIBLE_CLEAN · ✅ WIN",
            "   Northwestern State Demons vs West Florida Argonauts · TIP-OFF 2026-11-26 01:00 SAST",
            "      MONEYLINE full_game -> HOME @1.820 · ML 64.1% · ELIGIBLE_CLEAN · ✅ WIN",
            "   Utah State Aggies vs SMU Mustangs · TIP-OFF 2026-11-26 02:00 SAST",
            f"      TOTAL full_game 167.5 -> UNDER @1.909 · ML 59.8% · ELIGIBLE_CLEAN · {utah_state_grade}",
            "",
        ]
    )


def test_publisher_accepts_ticket_card_settlement_when_different_fixtures_share_leg_line(tmp_path):
    """NCAA_M 2026-11-25: two distinct fixtures sharing @1.556 / ML 69.1% must not collide.

    The Citadel vs SC Upstate (ACCA #2, ✅ WIN) and Mississippi State vs Wake
    Forest (ACCA #3, ⏳ PENDING) rendered identical leg selection lines beneath
    distinct TIP-OFF headers. Keying ticket legs by their TIP-OFF header +
    selection lets ACCA #4 settle to ✅ WIN (bank 114.769) while Mississippi
    State remains pending.
    """

    before = _ncaa_m_ticket_card_2026_11_25(
        citadel_grade="✅ WIN",
        miss_state_grade="⏳ PENDING",
        utah_state_grade="⏳ PENDING",
        acca4_grade="⏳ PENDING",
        bank_line="CURRENT PAPER BANK (all dates): 110.751 units · free 109.751 / reserved 1.000",
    )
    after = _ncaa_m_ticket_card_2026_11_25(
        citadel_grade="✅ WIN",
        miss_state_grade="⏳ PENDING",
        utah_state_grade="✅ WIN",
        acca4_grade="✅ WIN",
        bank_line="CURRENT PAPER BANK (all dates): 114.769 units · free 114.769 / reserved 0.000",
    )

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "ncaa_m" / "auto_tickets_2026-11-25.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(before, encoding="utf-8")

    artifact_file(
        tmp_path,
        "ncaa-m-artifact",
        "ncaa_m",
        "auto_tickets_2026-11-25.txt",
        after.encode("utf-8"),
    )

    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert first["settled_card_regressions_skipped"] == []
    assert first["copied"] == ["localdata/ncaa_m/auto_tickets_2026-11-25.txt"]
    assert "114.769 units" in destination.read_text(encoding="utf-8")
    assert "[PAPER 3-LEG ACCA #4] @5.018 — 1.000000 paper units — DraftKings · ✅ WIN" in (
        destination.read_text(encoding="utf-8")
    )

    second = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert second["settled_card_regressions_skipped"] == []
    assert second["copied"] == []
    assert second["unchanged"] == ["localdata/ncaa_m/auto_tickets_2026-11-25.txt"]


def test_publisher_rejects_ticket_leg_downgrade_even_when_sibling_leg_shares_line(tmp_path):
    """Downgrading a settled ticket leg back to PENDING stays blocked even if other legs settle."""

    current = _ncaa_m_ticket_card_2026_11_25(
        citadel_grade="✅ WIN",
        miss_state_grade="⏳ PENDING",
        utah_state_grade="⏳ PENDING",
        acca4_grade="⏳ PENDING",
        bank_line="CURRENT PAPER BANK (all dates): 110.751 units · free 109.751 / reserved 1.000",
    )
    # Stale artifact downgrades The Citadel leg back to PENDING even though
    # Mississippi State and Utah State both appear settled (net higher settled count).
    regressed_citadel = _ncaa_m_ticket_card_2026_11_25(
        citadel_grade="⏳ PENDING",
        miss_state_grade="✅ WIN",
        utah_state_grade="✅ WIN",
        acca4_grade="✅ WIN",
        bank_line="CURRENT PAPER BANK (all dates): 114.769 units · free 114.769 / reserved 0.000",
    )

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "ncaa_m" / "auto_tickets_2026-11-25.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(current, encoding="utf-8")

    artifact_file(
        tmp_path,
        "stale-ncaa-m-artifact",
        "ncaa_m",
        "auto_tickets_2026-11-25.txt",
        regressed_citadel.encode("utf-8"),
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert report["settled_card_regressions_skipped"] == [
        "localdata/ncaa_m/auto_tickets_2026-11-25.txt"
    ]
    assert destination.read_text(encoding="utf-8") == current


def test_card_grade_entries_keys_unpriced_spread_shadow_legs_by_tipoff_header():
    """Two unpriced->spread shadow rows sharing identical spread/odds/ML p get distinct subjects."""

    card = "\n".join(
        [
            "   Team Alpha vs Team Beta · TIP-OFF 2026-11-26 02:00 SAST",
            "      SPREAD full_game -6.5 -> HOME @1.909 DraftKings · ML p 72.0% · ✅ WIN",
            "   Team Gamma vs Team Delta · TIP-OFF 2026-11-26 03:00 SAST",
            "      SPREAD full_game -6.5 -> HOME @1.909 DraftKings · ML p 72.0% · ⏳ PENDING",
        ]
    )

    entries = _card_grade_entries(card)
    assert len(entries) == 2
    assert entries[0][0] == "settled"
    assert entries[1][0] == "pending"
    assert entries[0][1].startswith("Team Alpha vs Team Beta · TIP-OFF 2026-11-26 02:00 SAST | ")
    assert entries[1][1].startswith("Team Gamma vs Team Delta · TIP-OFF 2026-11-26 03:00 SAST | ")
    assert entries[0][1] != entries[1][1]


def test_publisher_accepts_new_pending_shadow_pick_alongside_settled_shadow_pick(tmp_path):
    """Adding a late pending pick to an already-settled shadow group must not look like a regression."""

    before = "\n".join(
        [
            "PRICED-INELIGIBLE AUDIT-ONLY SHADOW GROUPS (decimal odds ≥1.30; p ≥70%) — "
            "1 picks in 1 group (1 ✅ WIN; 10 exact-priced ineligible audited)",
            "  SHADOW GROUP 1 — 1 priced-ineligible audit-only pick (1 ✅ WIN)",
            "    [✅ WIN] Team Alpha vs Team Beta · 2026-11-26 01:00 SAST · forecast=aaa",
            "",
        ]
    )
    after = "\n".join(
        [
            "PRICED-INELIGIBLE AUDIT-ONLY SHADOW GROUPS (decimal odds ≥1.30; p ≥70%) — "
            "2 picks in 1 group (1 ✅ WIN, 1 ⏳ PENDING; 12 exact-priced ineligible audited)",
            "  SHADOW GROUP 1 — 2 priced-ineligible audit-only picks (1 ✅ WIN, 1 ⏳ PENDING)",
            "    [✅ WIN] Team Alpha vs Team Beta · 2026-11-26 01:00 SAST · forecast=aaa",
            "    [⏳ PENDING] Team Gamma vs Team Delta · 2026-11-26 03:00 SAST · forecast=bbb",
            "",
        ]
    )

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "ncaa_m" / "auto_tickets_2026-11-26.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(before, encoding="utf-8")
    artifact_file(
        tmp_path,
        "ncaa-m-artifact",
        "ncaa_m",
        "auto_tickets_2026-11-26.txt",
        after.encode("utf-8"),
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert report["settled_card_regressions_skipped"] == []
    assert report["copied"] == ["localdata/ncaa_m/auto_tickets_2026-11-26.txt"]
    assert destination.read_text(encoding="utf-8") == after


def test_publisher_still_rejects_settled_shadow_pick_downgrade(tmp_path):
    """Ignoring aggregate shadow headers must still block downgrading an individual settled pick."""

    settled = "\n".join(
        [
            "UNPRICED AUDIT-ONLY SHADOW GROUPS (≥70% HISTORICAL SUCCESS, n>10) — "
            "1 picks in 1 group (1 ✅ WIN; 5 audited)",
            "  SHADOW GROUP 1 — 1 audit-only pick (1 ✅ WIN)",
            "    [✅ WIN] Team Alpha vs Team Beta · 2026-11-26 01:00 SAST · forecast=aaa",
            "",
        ]
    )
    regressed = "\n".join(
        [
            "UNPRICED AUDIT-ONLY SHADOW GROUPS (≥70% HISTORICAL SUCCESS, n>10) — "
            "2 picks in 1 group (1 ✅ WIN, 1 ⏳ PENDING; 6 audited)",
            "  SHADOW GROUP 1 — 2 audit-only picks (1 ✅ WIN, 1 ⏳ PENDING)",
            "    [⏳ PENDING] Team Alpha vs Team Beta · 2026-11-26 01:00 SAST · forecast=aaa",
            "    [✅ WIN] Team Gamma vs Team Delta · 2026-11-26 03:00 SAST · forecast=bbb",
            "",
        ]
    )

    repo = tmp_path / "repo"
    destination = repo / "localdata" / "ncaa_w" / "auto_tickets_2026-11-26.txt"
    destination.parent.mkdir(parents=True)
    destination.write_text(settled, encoding="utf-8")
    artifact_file(
        tmp_path,
        "stale-ncaa-w-artifact",
        "ncaa_w",
        "auto_tickets_2026-11-26.txt",
        regressed.encode("utf-8"),
    )

    report = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert report["settled_card_regressions_skipped"] == [
        "localdata/ncaa_w/auto_tickets_2026-11-26.txt"
    ]
    assert destination.read_text(encoding="utf-8") == settled


def test_publisher_merges_monthly_pick_lifecycle_archives_and_blocks_stale_resurrection(tmp_path):
    """Settled archived freezes stay immutable in picks_lifecycle_archive_YYYY-MM.json
    and a stale artifact carrying that date cannot re-inflate pick_lifecycle_state.json."""

    import base64
    import gzip

    def _freeze(date: str, game_id: str, prob: float) -> dict:
        return {
            "schema_version": "magolide.pick_freeze",
            "target_date": date,
            "league": "NCAA_M",
            "game_id": game_id,
            "scheduled_utc": f"{date}T20:00:00Z",
            "decision_cutoff_utc": f"{date}T18:00:00Z",
            "frozen_at": f"{date}T18:05:00Z",
            "rows": [
                {
                    "pick_id": f"pick-{game_id}",
                    "forecast_id": f"pick-{game_id}",
                    "game_id": game_id,
                    "league": "NCAA_M",
                    "date": date,
                    "scheduled_utc": f"{date}T20:00:00Z",
                    "home": "Team A",
                    "away": "Team B",
                    "market": "moneyline",
                    "period": "full_game",
                    "selection": "home",
                    "raw_probability": prob,
                    "calibrated_probability": prob,
                    "bucket": "ELIGIBLE_CLEAN",
                    "price_evidence": "NAMED_BOOKMAKER_PRICE",
                    "grade_status": "pending",
                }
            ],
        }

    assert allowed_operator_file("picks_lifecycle_archive_2026-11.json")
    assert allowed_lifecycle_recovery_file("picks_lifecycle_archive_2026-11.json")

    old_freeze = _freeze("2026-11-12", "g-old", 0.65)
    recent_freeze = _freeze("2026-11-25", "g-new", 0.72)
    compressed = gzip.compress(
        (
            json.dumps({"2026-11-12": {"g-old": old_freeze}}, separators=(",", ":"), sort_keys=True)
            + "\n"
        ).encode(),
        compresslevel=9,
        mtime=0,
    )
    archive_envelope = {
        "schema_version": "magolide.pick_lifecycle_archive",
        "league": "NCAA_M",
        "month": "2026-11",
        "encoding": "gzip+base64",
        "frozen_by_date_gzip_b64": base64.b64encode(compressed).decode("ascii"),
    }
    archive_bytes = (
        json.dumps(archive_envelope, separators=(",", ":"), sort_keys=True) + "\n"
    ).encode()
    active_state = {
        "schema_version": "magolide.pick_lifecycle_state",
        "league": "NCAA_M",
        "pending_frozen_games": [["g-new", "2026-11-25T20:00:00Z"]],
        "dated_reports": {"2026-11-12": {"frozen_fixtures": 1}, "2026-11-25": {"frozen_fixtures": 1}},
        "frozen_by_date": {"2026-11-25": {"g-new": recent_freeze}},
    }

    # Initial repo still had old_freeze inside active pick_lifecycle_state.json.
    repo = tmp_path / "repo"
    dest_dir = repo / "localdata" / "ncaa_m"
    dest_dir.mkdir(parents=True)
    (dest_dir / "pick_lifecycle_state.json").write_text(
        json.dumps(
            {
                **active_state,
                "pending_frozen_games": [
                    ["g-old", "2026-11-12T20:00:00Z"],
                    ["g-new", "2026-11-25T20:00:00Z"],
                ],
                "frozen_by_date": {
                    "2026-11-12": {"g-old": old_freeze},
                    "2026-11-25": {"g-new": recent_freeze},
                },
            }
        )
    )

    # First run publishes both the archive and the trimmed active state.
    artifact_file(
        tmp_path,
        "run-1",
        "ncaa_m",
        "picks_lifecycle_archive_2026-11.json",
        archive_bytes,
    )
    artifact_file(
        tmp_path,
        "run-1",
        "ncaa_m",
        "pick_lifecycle_state.json",
        json.dumps(active_state).encode(),
    )
    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert "localdata/ncaa_m/picks_lifecycle_archive_2026-11.json" in first["copied"]
    assert "localdata/ncaa_m/pick_lifecycle_state.json" in first["copied"]

    persisted_active = json.loads((dest_dir / "pick_lifecycle_state.json").read_text())
    assert list(persisted_active["frozen_by_date"]) == ["2026-11-25"]
    assert persisted_active["pending_frozen_games"] == [["g-new", "2026-11-25T20:00:00Z"]]
    persisted_env = json.loads((dest_dir / "picks_lifecycle_archive_2026-11.json").read_text())
    persisted_archive = json.loads(
        gzip.decompress(base64.b64decode(persisted_env["frozen_by_date_gzip_b64"]))
    )
    assert list(persisted_archive) == ["2026-11-12"]

    # Second run: a stale artifact carrying 2026-11-12 in active state must NOT resurrect it.
    stale_dir = tmp_path / "stale-artifacts"
    stale_path = stale_dir / "old-run" / "localdata" / "ncaa_m" / "pick_lifecycle_state.json"
    stale_path.parent.mkdir(parents=True)
    stale_path.write_text(
        json.dumps(
            {
                **active_state,
                "frozen_by_date": {
                    "2026-11-12": {"g-old": old_freeze},
                    "2026-11-25": {"g-new": recent_freeze},
                },
            }
        )
    )
    second = merge_downloaded_localdata(stale_dir, repo)
    assert second["copied"] == []
    assert list(json.loads((dest_dir / "pick_lifecycle_state.json").read_text())["frozen_by_date"]) == [
        "2026-11-25"
    ]

    # Third run: a conflicting mutation to the archived freeze MUST raise ValueError.
    tampered_dir = tmp_path / "tampered-artifacts"
    tampered_path = tampered_dir / "bad-run" / "localdata" / "ncaa_m" / "pick_lifecycle_state.json"
    tampered_path.parent.mkdir(parents=True)
    tampered_path.write_text(
        json.dumps(
            {
                **active_state,
                "frozen_by_date": {
                    "2026-11-12": {"g-old": _freeze("2026-11-12", "g-old", 0.99)},
                    "2026-11-25": {"g-new": recent_freeze},
                },
            }
        )
    )
    with pytest.raises(ValueError, match="differs from archived evidence"):
        merge_downloaded_localdata(tampered_dir, repo)


def test_compact_ticket_receipt_and_state_strip_segment_book_brier_and_keep_counts():
    from scripts.publish_localdata import (
        _compact_ticket_receipt,
        _git_durable_bytes_from_raw,
    )

    receipt = {
        "schema_version": "magolide.paper_ticket_receipt",
        "accas": [
            {
                "legs": [{"forecast_id": "f1", "game_id": "g1"}],
                "individual_pick_filter": {
                    "status": "applied",
                    "candidate_pick_count": 4,
                    "qualifying_pick_count": 2,
                    "excluded_worse_than_book_brier_count": 1,
                    "segment_book_brier": {
                        "NBA:spread:full_game:espn:v1": {
                            "n": 35,
                            "model_brier": 0.232,
                            "book_brier": 0.246,
                            "beats_book": True,
                        }
                    },
                    "candidate_band_details": {
                        "f1": {"qualifies": True, "observed_roi": 0.12},
                        "f2": {"qualifies": False, "observed_roi": -0.05},
                    },
                },
            }
        ],
    }

    compacted = _compact_ticket_receipt(receipt)
    pick_filter = compacted["accas"][0]["individual_pick_filter"]
    assert pick_filter["excluded_worse_than_book_brier_count"] == 1
    assert "segment_book_brier" not in pick_filter
    assert list(pick_filter["candidate_band_details"]) == ["f1"]

    state_raw = json.dumps(
        {
            "schema_version": "magolide.paper_ticket_state",
            "scans": [{"k": "v"}],
            "last_generated_utc": "2026-12-01T10:47:17Z",
            "frozen_by_date": {
                "2026-12-01": {
                    "no_bet": True,
                    "no_bet_decision": {
                        "decision_id": "d1",
                        "paper_pick_filter": {
                            "status": "no_book_beating_segment_candidates",
                            "excluded_worse_than_book_brier_count": 12,
                            "segment_book_brier": {"NBA:ml": {"n": 80}},
                        },
                    },
                }
            },
        }
    ).encode()
    compacted_state = json.loads(
        _git_durable_bytes_from_raw(
            state_raw,
            name="auto_tickets_state.json",
            source=Path("auto_tickets_state.json"),
        )
    )
    assert "scans" not in compacted_state
    assert "last_generated_utc" not in compacted_state
    persisted_filter = compacted_state["frozen_by_date"]["2026-12-01"]["no_bet_decision"][
        "paper_pick_filter"
    ]
    assert persisted_filter["excluded_worse_than_book_brier_count"] == 12
    assert "segment_book_brier" not in persisted_filter


def test_history_status_is_published_for_every_lane_and_stable_on_repeat(tmp_path):
    """The cross-league card's HISTORY line reads every lane's history_status.json,
    so unlike the ABA receipts this file is admitted for all lanes, byte for byte."""
    status = {
        "league": "AUSTRALIA_NBL",
        "reconciled_finals": 24,
        "min_history_games": 20,
        "min_residual_games": 20,
        "first_forecast_floor": 40,
    }
    raw = json.dumps(status, sort_keys=True).encode()
    artifact_file(tmp_path, "nbl-artifact", "australia_nbl", "history_status.json", raw)
    artifact_file(tmp_path, "kbl-artifact", "south_korea_kbl", "history_status.json", raw)
    repo = tmp_path / "repo"
    first = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert sorted(first["copied"]) == [
        "localdata/australia_nbl/history_status.json",
        "localdata/south_korea_kbl/history_status.json",
    ]
    assert (repo / "localdata" / "australia_nbl" / "history_status.json").read_bytes() == raw
    repeated = merge_downloaded_localdata(tmp_path / "artifacts", repo)
    assert sorted(repeated["unchanged"]) == sorted(first["copied"])
