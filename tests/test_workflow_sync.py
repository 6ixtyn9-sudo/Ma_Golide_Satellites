from __future__ import annotations

import re
import subprocess
from pathlib import Path

from ingestion.league_registry import SPECS

# The live workflow is .github/workflows/ingestion.yml, the single copy (it
# requires `workflows` permission to update, so it is applied by hand from a
# complete file). These tests pin its contract so a partial manual edit cannot
# silently change preflight or runtime semantics.


def _extract_allowlist_blocks(text: str) -> list[str]:
    blocks = [m.group(0) for m in re.finditer(r"allowed = tuple\(.*?\)\s*\)", text, re.DOTALL)]
    assert blocks, "allowlist block not found in workflow"
    return blocks


def test_workflow_allowlist_blocks():
    repo = Path(__file__).resolve().parents[1]
    installed = repo / ".github" / "workflows" / "ingestion.yml"
    assert installed.exists(), f"missing {installed}"
    blocks = _extract_allowlist_blocks(installed.read_text())
    # Withdrawn sidecars remain recoverable; no-bet decisions are inline in
    # auto_tickets_state.json and must not grow a per-date recovery surface.
    assert all("withdrawn" in block for block in blocks)
    assert all("no_bet" not in block for block in blocks)
    assert all("euroleague_consensus_paper" not in block for block in blocks)
    # Structured pick JSON is cache/artifact-only for every league, so
    # restoration must not delete it before replacing Git-durable files.
    assert all("picks_{date}.json" not in block for block in blocks)
    assert all("picks_{date}_lifecycle" not in block for block in blocks)
    assert all("pick_freeze" not in block for block in blocks)


def test_gitignore_allows_every_git_durable_operator_artifact():
    repo = Path(__file__).resolve().parents[1]
    durable_paths = (
        "localdata/theoddsapi_budget.json",
        "localdata/nba/picks_2026-11-18.txt",
        "localdata/nba/pick_lifecycle_state.json",
        "localdata/nba/picks_lifecycle_archive_2026-11.json",
        "localdata/nba/coverage_gap_2026-11-18.json",
        "localdata/nba/archive_manifest.json",
        "localdata/nba/auto_tickets_2026-11-18_decision.json",
        "localdata/aba_league/history_receipts.json",
        "localdata/greece_basket_league/history_status.json",
        # The cross-league card, its running total, and the cell-evidence ledger
        # the card's cell reads are built from. The ledger is the only durable
        # copy of a leg's devigged market probability: if the ignore rules drop
        # it, every run rewrites it into a void and the evidence never accrues.
        "localdata/magolide/auto_ticket_2026-12-15.txt",
        "localdata/magolide/auto_ticket_performance.txt",
        "localdata/magolide/cell_ledger.jsonl",
    )
    for relative_path in durable_paths:
        result = subprocess.run(
            ["git", "check-ignore", "-q", relative_path],
            cwd=repo,
            check=False,
        )
        assert result.returncode == 1, f"durable publisher artifact is ignored: {relative_path}"


def test_gitignore_rejects_retired_sidecars_and_consensus_board_artifacts():
    repo = Path(__file__).resolve().parents[1]
    for relative_path in (
        "localdata/nba/auto_tickets_2026-11-18_preview.txt",
        "localdata/nba/pick_freeze_2026-11-18_0123456789abcdef.json",
        "localdata/euroleague/euroleague_consensus_paper_2026-11-18.txt",
        "localdata/euroleague/euroleague_consensus_paper_2026-11-18_roster.json",
    ):
        result = subprocess.run(
            ["git", "check-ignore", "-q", relative_path],
            cwd=repo,
            check=False,
        )
        assert result.returncode == 0


def test_no_fixture_pick_freeze_sidecars_are_tracked_in_any_league():
    """Inline lifecycle state is the sole durable home for fixture snapshots."""

    repo = Path(__file__).resolve().parents[1]
    tracked = subprocess.run(
        ["git", "ls-files", "-z"],
        cwd=repo,
        check=True,
        capture_output=True,
    ).stdout.decode().split("\0")
    sidecars = [
        path
        for path in tracked
        if re.fullmatch(
            r"localdata/[^/]+/pick_freeze_\d{4}-\d{2}-\d{2}_[0-9a-f]{16}\.json",
            path,
        )
    ]
    assert not sidecars, f"retired fixture-freeze sidecars are tracked: {sidecars}"


def test_gitignore_keeps_structured_pick_json_artifact_only_for_every_league():
    repo = Path(__file__).resolve().parents[1]
    states = tuple(spec.state_key for spec in SPECS)
    assert states
    for state in states:
        for name in (
            "picks_2026-11-18.json",
            "picks_2026-11-18_lifecycle.json",
            "pick_freeze_2026-11-18_0123456789abcdef.json",
        ):
            result = subprocess.run(
                ["git", "check-ignore", "-q", f"localdata/{state}/{name}"],
                cwd=repo,
                check=False,
            )
            assert result.returncode == 0, f"structured pick JSON is globally visible: {state}/{name}"


def test_operator_state_restore_uses_latest_main_not_event_sha():
    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        assert (
            "git fetch --no-tags origin +refs/heads/main:refs/remotes/origin/main" in text
        )
        assert 'MAIN_REF=refs/remotes/origin/main' in text
        assert 'git cat-file -e "${MAIN_REF}:${STATE_DIR}"' in text
        restore = 'git restore --source="$MAIN_REF" --worktree -- "$STATE_DIR"'
        assert restore in text
        recovery = "Recover retained artifact-only pick ledgers after a cold cache"
        assert recovery in text
        assert text.index(restore) < text.index(recovery)
        assert "python scripts/recover_pick_ledgers.py" in text
        assert "--state-key \"$STATE_KEY\"" in text
        assert "--repository \"$GITHUB_REPOSITORY\"" in text
        assert 'actions: read' in text
        assert 'git cat-file -e "HEAD:${STATE_DIR}"' not in text


def test_workflow_keeps_keyless_fallback_and_wires_optional_provider_secrets():
    repo = Path(__file__).resolve().parents[1]
    installed = repo / ".github" / "workflows" / "ingestion.yml"
    for path in (installed,):
        text = path.read_text()
        assert 'ALLOW_MAGOLIDE_WRITES: "true"' in text
        assert 'ALLOW_NOTIFICATION_WRITES: "false"' in text
        optional_provider_secrets = {
            "THE_ODDS_API_KEY",
            "PREDIXSPORT_API_KEY",
        }
        wired_secrets = set(re.findall(r"secrets\.([A-Z0-9_]+)", text))
        assert wired_secrets == optional_provider_secrets
        # The direct odds key is deliberately unavailable at job scope. A
        # scheduler-issued permit step injects it only for an automated,
        # pre-reserved ticket-acquisition window; manual dispatch gets none.
        assert "THE_ODDS_API_KEY: ${{ secrets.THE_ODDS_API_KEY }}" not in text
        assert "ODDS_API_SECRET: ${{ secrets.THE_ODDS_API_KEY }}" in text
        assert "PREDIXSPORT_API_KEY: ${{ secrets.PREDIXSPORT_API_KEY }}" in text
        assert "${{ vars." not in text
        assert "required_secret" not in text
        # The static seven-row matrix is emitted by the read-only adaptive gate,
        # so idle external ticks do not start a full league job.
        assert "matrix: ${{ fromJSON(needs.gate.outputs.matrix) }}" in text
        assert "python scripts/adaptive_gate.py" in text
        assert "TARGET_DATE: ${{ matrix.target_date }}" in text
        assert "steps.target.outputs.date" not in text
        assert "schedule:" not in text
        assert "cron:" not in text
        assert "available=true" in text
        assert "repository_dispatch:" in text
        assert "types: [magolide-scheduled-tick]" in text
        assert 'case "$EVENT_NAME:$EVENT_ACTION" in' in text
        assert "repository_dispatch:magolide-scheduled-tick)" in text
        assert "schedule:*" not in text
        assert '[ "$AUTOMATED_TICK" = "true" ] && [ "$ALLOW_MAGOLIDE_WRITES" = "true" ]' in text
        cache = text.split("name: Persist league-isolated evidence-verified cache epoch", 1)[1].split(
            "uses: actions/cache/save@v4", 1
        )[0]
        assert "github.event_name == 'workflow_dispatch'" not in cache
        assert "github.event_name == 'repository_dispatch'" in cache
        assert "github.event.action == 'magolide-scheduled-tick'" in cache


def test_adaptive_gate_skips_idle_external_ticks_but_keeps_manual_rehearsals_full():
    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        gate = text.split("  gate:\n", 1)[1].split("\n  preflight:", 1)[0]
        assert "Adaptive schedule and operator-state gate" in gate
        assert "git restore --source=refs/remotes/origin/main --worktree -- localdata" in gate
        assert "latest_main_operator_state_unavailable" in gate
        assert "manual_read_only_rehearsal" in gate
        assert "python scripts/adaptive_gate.py" in gate
        preflight = text.split("  preflight:\n", 1)[1].split("\n  odds-budget:", 1)[0]
        assert "needs: gate" not in preflight
        assert "if: needs.gate.outputs.run_any" not in preflight
        assert "gate itself cannot start" in preflight
        budget = text.split("  odds-budget:\n", 1)[1].split("\n  league:", 1)[0]
        assert "Reserve The Odds API free-tier budget" in budget
        assert "needs: [gate, preflight]" in budget
        assert "scripts/odds_budget.py reserve" in budget
        assert "THE_ODDS_API_KEY" not in budget
        league = text.split("  league:\n", 1)[1].split("\n  publish-localdata:", 1)[0]
        assert "needs: [gate, preflight, odds-budget]" in league
        assert "needs.gate.outputs.run_any == 'true'" in league
        assert "THE_ODDS_API_REQUIRE_PERMIT=true" in league
        assert "--skip-book-acquisition" in league
        assert "matrix: ${{ fromJSON(needs.gate.outputs.matrix) }}" in league


def test_successful_lanes_publish_despite_a_failed_matrix_sibling():
    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        artifact = text.split("name: Upload successful league reports and recovery evidence", 1)[1].split(
            "uses: actions/upload-artifact@v4", 1
        )[0]
        assert "if: success()" in artifact
        assert "${{ env.LOCALDATA }}/history_receipts.json" in text
        # The lane's count-only history standing rides the same artifact; the
        # cross-league card's HISTORY footer and Git both read the merged file.
        upload = text.split("name: Upload successful league reports and recovery evidence", 1)[1].split(
            "name: Preserve durable pick lifecycle evidence from an interrupted lane", 1
        )[0]
        assert "${{ env.LOCALDATA }}/history_status.json" in upload
        recovery = text.split(
            "name: Preserve durable pick lifecycle evidence from an interrupted lane", 1
        )[1].split("\n\n  publish-localdata:", 1)[0]
        assert "failure()" in recovery
        assert "MaGolide-lifecycle-${{ matrix.state_key }}" in text
        assert "pick_freeze_*.json" not in recovery
        assert "pick_lifecycle_state.json" in recovery
        assert "picks_*.json" in recovery
        assert "auto_tickets_" not in recovery
        assert "euroleague_consensus_paper" not in recovery
        assert "history_status" not in recovery
        publish = text.split("publish-localdata:", 1)[1].split("runs-on:", 1)[0]
        assert "needs: [gate, preflight, odds-budget, league]" in text
        assert "needs.preflight.result == 'success'" in publish
        assert "needs.league.result == 'success'" not in publish
        assert "always()" in publish


def test_only_named_automated_triggers_can_publish_a_durable_operator_decision():
    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        publish = text.split("publish-localdata:", 1)[1].split("runs-on:", 1)[0]
        assert "github.event_name == 'schedule'" not in publish
        assert "github.event_name == 'repository_dispatch'" in publish
        assert "github.event.action == 'magolide-scheduled-tick'" in publish
        assert "needs.gate.outputs.run_any == 'true'" in publish
        assert "workflow_dispatch" not in publish
        assert "Manual dispatch uploads artifacts but cannot publish." in publish


def test_workflow_uses_verified_release_checkpoint_for_cold_cache_recovery_and_compacts_mutable_state():
    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        assert "Restore verified canonical checkpoint after a cold cache" in text
        assert "python scripts/release_archive.py restore" in text
        assert "ALLOW_MAGOLIDE_WRITES=true python scripts/recover_warehouse.py" in text
        assert "Build compact canonical release checkpoints" in text
        assert "python scripts/release_archive.py build" in text
        assert "Upload verified checkpoints to GitHub Releases" in text
        assert "magolide-state-current" in text
        assert "gh release upload" in text
        assert "Compact mutable Git state after checkpoint upload" in text
        assert "--compact-existing" in text
        assert "steps.release-checkpoints.outputs.available == 'true'" in text


def test_evidence_verified_cache_epoch_applies_to_every_league():
    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        assert "Restore league-isolated evidence-verified cache epoch" in text
        assert "Persist league-isolated evidence-verified cache epoch" in text
        assert text.count("magolide-localdata-evidence-v1-") == 3
        # No league may fall back to a pre-policy cache namespace.
        assert "magolide-localdata-v4-" not in text
        assert "magolide-localdata-ncaa_w-identity-v1-" not in text
        assert "matrix.league != 'NCAA_W'" not in text
        assert "matrix.league == 'NCAA_W'" not in text


def test_a_lane_cap_above_the_tick_requires_a_serialising_concurrency_group():
    """The guard is overlap, not a magic number.

    The lane cap was 60 minutes while a tick was hourly, and the reasoning was
    that a longer cap would restore overlap. That reasoning was incomplete: the
    workflow already declares

        concurrency:
          group: magolide-automatic-available-leagues
          cancel-in-progress: false

    so a long run makes the next tick *queue*; it cannot run beside it. What a
    long cap really costs is that a wedged lane holds the group (and therefore
    every later tick) for its whole length, so the cap must stay inside a
    bounded number of hours and the serialisation must be present for any cap
    above the tick interval.

    The cap was raised from 60 to 360 on 2026-11-23T19:59Z after a healthy run
    measured 54 minutes. Pinning 60 blocked every tick from 20:37 onward on this
    assertion -- nine hours of acquired-nothing to protect a number the
    concurrency group already guaranteed. Hence: assert the property, not the
    constant.
    """

    repo = Path(__file__).resolve().parents[1]
    for path in (repo / ".github" / "workflows" / "ingestion.yml",):
        text = path.read_text()
        league = text.split("\n  league:\n", 1)[1].split("\n  publish-localdata:", 1)[0]
        cap = re.search(r"timeout-minutes:\s*(\d+)", league)
        assert cap is not None, f"{path} league job declares no timeout"
        minutes = int(cap.group(1))

        # A typo guard: no lane may hold a runner for a working day.
        assert minutes <= 6 * 60, (
            f"{path} lets a lane hold a runner for {minutes} minutes; anything "
            "beyond six hours is a typo, not a policy"
        )
        if minutes > 60:
            # Above the hourly tick, a run must queue behind its predecessor
            # rather than run beside it.
            assert re.search(
                r"^concurrency:\s*\n\s+group:\s*\S+\s*\n\s+cancel-in-progress:\s*false\s*$",
                text,
                re.M,
            ), (
                f"{path} allows a {minutes}-minute lane without a serialising "
                "concurrency group; overlapping ticks would then acquire twice"
            )
