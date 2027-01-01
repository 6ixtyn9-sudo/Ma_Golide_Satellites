"""A book provider that never fires must say so in committed evidence.

Issue #330: theoddsapi priced 0 of 4,772 frozen legs while budget permits
were issued. ``book_provider_status`` was computed every run but written only
into the pruned cache report, so no committed file could distinguish
"credential absent" from "permit rejected" from "fetched, identity-unmatched"
from "fetched, empty". The count-only ``book_provider_state.json`` sidecar
(same class as ``history_status.json``) carries that standing into Git.

These tests drive the collector/writer directly; a full lane run needs a
warehouse and a network, and neither is what this behaviour is about.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path


SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS))

import daily  # noqa: E402

from scripts.publish_localdata import allowed_operator_file  # noqa: E402


def _report(status: dict) -> dict:
    return {"mode": "write", "book_provider_status": status}


def test_collector_merges_nested_reports_last_wins():
    reports = [
        _report({"theoddsapi": {"enabled": False, "status": "disabled"}}),
        {"commands": [_report({"theoddsapi": {"enabled": True, "status": "fetched"}})]},
    ]
    merged = daily._collect_book_provider_status(reports)
    assert merged == {"theoddsapi": {"enabled": True, "status": "fetched"}}


def test_collector_keeps_only_count_keys():
    reports = [_report({
        "theoddsapi": {
            "enabled": True,
            "status": "identity_unmatched",
            "snapshots_fetched": 40,
            "snapshots_mapped": 0,
            "identity_rejections": 40,
            "receipt": {"url": "https://example.invalid/x"},
        }
    })]
    merged = daily._collect_book_provider_status(reports)
    assert merged["theoddsapi"] == {
        "enabled": True,
        "status": "identity_unmatched",
        "snapshots_fetched": 40,
        "snapshots_mapped": 0,
        "identity_rejections": 40,
    }


def test_collector_ignores_offline_fixture_replay_statuses():
    replay = _report({
        "theoddsapi": {
            "enabled": False,
            "status": "disabled",
            "detail": "offline fixture replay: no network reads",
        }
    })
    assert daily._collect_book_provider_status([replay]) == {}


def test_writer_persists_compact_sidecar(tmp_path):
    reports = [_report({
        "theoddsapi": {
            "enabled": False,
            "status": "disabled",
            "detail": "optional provider credential is not configured",
        },
        "espn": {"enabled": True, "status": "fetched", "snapshots_mapped": 12},
    })]
    path = daily._write_book_provider_state(tmp_path, league="NCAA_M", reports=reports)
    assert path is not None
    payload = json.loads((tmp_path / "book_provider_state.json").read_text())
    assert payload["league"] == "NCAA_M"
    assert payload["providers"]["theoddsapi"]["status"] == "disabled"
    assert "credential is not configured" in payload["providers"]["theoddsapi"]["detail"]
    assert payload["providers"]["espn"]["snapshots_mapped"] == 12


def test_writer_skips_when_no_provider_status(tmp_path):
    assert daily._write_book_provider_state(
        tmp_path, league="NBA", reports=[{"mode": "write"}]
    ) is None
    assert not (tmp_path / "book_provider_state.json").exists()


def test_sidecar_filename_is_publish_allowlisted():
    assert allowed_operator_file("book_provider_state.json")
    assert not allowed_operator_file("book_provider_state.json.tmp")
