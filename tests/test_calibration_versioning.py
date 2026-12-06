"""Version-aware calibration segmentation: deterministic fingerprints,
explicit legacy handling, and no silent merging across versions."""

from dataclasses import replace

import pytest

from forecasting.harness import (
    CalibrationConfig,
    apply_profiles,
    build_profiles,
    config_fingerprint,
)
from forecasting.model import ForecastConfig, HistoryModel
from forecasting.types import LEGACY_VERSION_TAG, Forecast
from ingestion.models import Prediction


def _record(
    game_id: str,
    scheduled: str,
    probability: float,
    outcome,
    *,
    source: str = "provider:test",
    version=None,
    team_history=None,
    league: str = "NBA",
) -> Forecast:
    return Forecast(
        game_id=game_id,
        league=league,
        scheduled_utc=scheduled,
        home_name="Home",
        away_name="Away",
        market="moneyline",
        period="full_game",
        selection="home",
        raw_probability=probability,
        alternative_probabilities={"home": probability, "away": 1 - probability},
        source=source,
        outcome=outcome,
        calibration_version=version,
        team_history=team_history,
    )


def test_config_fingerprint_is_deterministic_and_order_insensitive():
    first = config_fingerprint({"half_life": 14.0, "prior": 30})
    second = config_fingerprint({"prior": 30, "half_life": 14.0})
    assert first == second
    assert len(first) == 12
    # 30 and 30.0 are the same configuration
    assert config_fingerprint({"half_life": 14.0, "prior": 30.0}) == config_fingerprint(
        {"half_life": 14, "prior": 30}
    )


def test_config_fingerprint_changes_with_prediction_relevant_config():
    base = config_fingerprint({"shrinkage": 8.0, "half_life": 20.0})
    assert config_fingerprint({"shrinkage": 8.0, "half_life": 21.0}) != base
    assert config_fingerprint({"shrinkage": 9.0, "half_life": 20.0}) != base


def test_config_fingerprint_rejects_unserializable_components():
    with pytest.raises(ValueError):
        config_fingerprint({"bad": {1, 2}})


@pytest.mark.parametrize("version", ["", "legacy", 7])
def test_reserved_or_invalid_calibration_versions_are_rejected(version):
    with pytest.raises(ValueError, match="calibration_version"):
        _record("g1", "2026-11-12T20:00:00Z", 0.7, "win", version=version)


def test_records_without_version_carry_explicit_legacy_tag():
    row = _record("g1", "2026-11-12T20:00:00Z", 0.7, "win")
    assert row.version_tag == LEGACY_VERSION_TAG == "legacy"
    assert row.versioned_segment_key == (
        "NBA",
        "moneyline",
        "full_game",
        "provider:test",
        "legacy",
    )
    assert row.to_dict()["calibration_version"] is None


def test_versioned_records_carry_their_tag_through_serialization():
    row = _record("g1", "2026-11-12T20:00:00Z", 0.7, "win", version="a1b2c3d4e5f6")
    assert row.version_tag == "a1b2c3d4e5f6"
    assert row.to_dict()["calibration_version"] == "a1b2c3d4e5f6"


def test_history_model_version_fingerprints_all_prediction_config():
    default = HistoryModel(ForecastConfig()).calibration_version
    equivalent = HistoryModel(ForecastConfig()).calibration_version
    changed = HistoryModel(
        ForecastConfig(recent_half_life_games=21.0)
    ).calibration_version
    assert default == equivalent
    assert default.startswith("team_history_empirical-")
    assert changed != default


def test_provider_versions_use_model_metadata_not_per_event_revisions():
    model = HistoryModel(ForecastConfig())
    prediction = Prediction(
        game_id="g1",
        provider="espn",
        observed_utc="2026-11-12T10:00:00Z",
        model="espn-bpi",
        model_version="bpi-2026.1",
        produced_by="ESPN BPI",
        prob_home=0.7,
        prob_away=0.3,
        source_revision="event-revision-a",
    )
    original = model._prediction_calibration_version(prediction)
    changed_event = model._prediction_calibration_version(
        replace(
            prediction,
            game_id="g2",
            observed_utc="2026-11-13T10:00:00Z",
            source_revision="event-revision-b",
            prob_home=0.6,
            prob_away=0.4,
        )
    )
    changed_model = model._prediction_calibration_version(
        replace(prediction, model_version="bpi-2026.2")
    )
    changed_producer_label = model._prediction_calibration_version(
        replace(prediction, produced_by="ESPN BPI revised model")
    )
    adapter_versioned = model._prediction_calibration_version(
        replace(prediction, model_version="adapter:espn-bpi")
    )
    assert original == changed_event
    assert original.startswith("provider_prediction-")
    assert changed_model != original
    # Payload producer labels remain provenance, not segmentation keys: a
    # per-row editor/name change must not fragment a model's calibration n.
    assert changed_producer_label == original
    assert adapter_versioned != original  # old unversioned evidence stays isolated

    hybrid = model._prediction_calibration_version(prediction, hybrid=True)
    changed_history_config = HistoryModel(
        ForecastConfig(recent_half_life_games=21.0)
    )._prediction_calibration_version(prediction, hybrid=True)
    assert hybrid.startswith("history_provider_hybrid-")
    assert changed_history_config != hybrid


def test_predixsport_producer_labels_use_only_closed_model_phase_tags():
    model = HistoryModel(ForecastConfig())
    prediction = Prediction(
        game_id="g1",
        provider="predixsport",
        observed_utc="2026-11-12T10:00:00Z",
        model="predixsport-nba",
        model_version="adapter:predixsport",
        produced_by="predixsport-nba-earlyseason",
        prob_home=0.7,
        prob_away=0.3,
    )
    earlyseason = model._prediction_calibration_version(prediction)
    same_phase = model._prediction_calibration_version(
        replace(prediction, produced_by="PREDIXSPORT-NBA-EARLYSEASON ")
    )
    mature = model._prediction_calibration_version(
        replace(prediction, produced_by="predixsport-nba-mature-model")
    )
    no_phase = model._prediction_calibration_version(replace(prediction, produced_by=None))
    arbitrary_label = model._prediction_calibration_version(
        replace(prediction, produced_by="editor-managed payload label")
    )

    assert earlyseason == same_phase
    assert mature != earlyseason
    assert no_phase == arbitrary_label


def test_hardwood_daily_build_hashes_pool_under_semantic_model_version():
    model = HistoryModel(ForecastConfig())
    build_a = Prediction(
        game_id="g1",
        provider="hardwood",
        observed_utc="2026-11-28T10:00:00Z",
        model="hardwood",
        model_version="2026.08.1+4df31239",
        produced_by="Hardwood",
        prob_home=0.62,
        prob_away=0.38,
    )
    build_b = replace(
        build_a,
        game_id="g2",
        observed_utc="2026-11-29T10:00:00Z",
        model_version="2026.08.1+5289f584",
    )
    minor_bump = replace(build_a, model_version="2026.08.2+11111111")

    assert model._prediction_calibration_version(build_a) == model._prediction_calibration_version(
        build_b
    )
    assert model._prediction_calibration_version(
        build_a, hybrid=True
    ) == model._prediction_calibration_version(build_b, hybrid=True)
    assert model._prediction_calibration_version(minor_bump) != model._prediction_calibration_version(
        build_a
    )


def test_stamped_forecast_ids_change_but_legacy_ids_remain_stable():
    legacy = _record("g1", "2026-11-12T20:00:00Z", 0.7, "win")
    same_legacy = _record("g1", "2026-11-12T20:00:00Z", 0.7, "win")
    stamped_a = _record("g1", "2026-11-12T20:00:00Z", 0.7, "win", version="cfg-a")
    stamped_b = _record("g1", "2026-11-12T20:00:00Z", 0.7, "win", version="cfg-b")
    assert legacy.forecast_id == same_legacy.forecast_id
    assert stamped_a.forecast_id != stamped_b.forecast_id
    assert legacy.forecast_id != stamped_a.forecast_id


def test_legacy_grouping_matches_historical_four_tuple_semantics():
    rows = [
        _record("g1", "2026-11-12T20:00:00Z", 0.7, "win"),
        _record("g2", "2026-11-12T21:00:00Z", 0.6, "loss"),
        _record("g3", "2026-11-12T22:00:00Z", 0.8, "win", league="NCAA"),
        _record("g4", "2026-11-12T23:00:00Z", 0.9, "win", league="NCAA"),
        _record("g5", "2026-11-13T00:00:00Z", 0.5, "push"),
    ]
    profiles = build_profiles(rows)
    manual: dict = {}
    for row in rows:
        manual.setdefault(row.segment_key, []).append(row)
    assert {key[:4] for key in profiles} == set(manual)
    for key, profile in profiles.items():
        assert key[-1] == "legacy" and len(key) == 5
        expected_n = len(
            [r for r in manual[key[:4]] if r.outcome in {"win", "loss"}]
        )
        assert profile.n == expected_n
        serialized = profile.to_dict()
        assert serialized["calibration_version"] == "legacy"
        assert serialized["league"] == key[0]


def test_versions_never_merge_and_legacy_never_merges_with_versions():
    segment_rows = [
        _record("g1", "2026-11-12T20:00:00Z", 0.7, "win", version=None),
        _record("g2", "2026-11-12T21:00:00Z", 0.7, "win", version=None),
        *[
            _record(f"v{i}", "2026-11-12T22:00:00Z", 0.7, "win", version="ver_a")
            for i in range(5)
        ],
        *[
            _record(f"w{i}", "2026-11-12T23:00:00Z", 0.7, "loss", version="ver_b")
            for i in range(5)
        ],
    ]
    profiles = build_profiles(segment_rows)
    assert len(profiles) == 3
    tags = {key[4] for key in profiles}
    assert tags == {"legacy", "ver_a", "ver_b"}
    assert profiles[(*segment_rows[0].segment_key, "legacy")].adjustment > 0
    assert profiles[(*segment_rows[0].segment_key, "ver_b")].adjustment < 0


def test_apply_matches_only_same_version_profile():
    history = [
        _record(f"h{i}", "2026-11-12T20:00:00Z", 0.7, "win") for i in range(8)
    ]
    profiles = build_profiles(history)
    legacy_forecast = _record("f1", "2026-11-13T02:00:00Z", 0.6, None)
    versioned_forecast = _record("f2", "2026-11-13T02:00:00Z", 0.6, None, version="other")
    apply_profiles([legacy_forecast, versioned_forecast], profiles, CalibrationConfig())
    assert legacy_forecast.calibration["status"] == "provisional"
    assert legacy_forecast.calibrated_probability != legacy_forecast.raw_probability
    assert legacy_forecast.calibration["calibration_version"] == "legacy"
    # A different version must not borrow another version's evidence.
    assert versioned_forecast.calibration["status"] == "no_history"
    assert versioned_forecast.calibrated_probability == versioned_forecast.raw_probability
    assert versioned_forecast.calibration["calibration_version"] == "other"


def test_legacy_calibration_math_is_unchanged():
    rows = [
        _record(f"h{i}", "2026-11-12T20:00:00Z", 0.7, "win") for i in range(40)
    ]
    additive_cfg = CalibrationConfig(use_platt=False)
    profiles = build_profiles(rows, additive_cfg)
    forecast = _record("f1", "2026-11-13T02:00:00Z", 0.7, None)
    apply_profiles([forecast], profiles, additive_cfg)
    expected_adjustment = (40 / (40 + 30)) * (1.0 - 0.7)
    expected = min(0.99, max(0.01, 0.7 + expected_adjustment))
    assert forecast.calibrated_probability == pytest.approx(expected)
    assert forecast.calibration["calibration_method"] == "additive"
    assert forecast.eligibility["acca_eligible"] is False
    assert "no_exact_bookmaker_market" in forecast.eligibility["reasons"]
    # Default config keeps the additive shrink below ``platt_min_samples`` ...
    platt_forecast = _record("f2", "2026-11-13T02:00:00Z", 0.7, None)
    apply_profiles([platt_forecast], build_profiles(rows), CalibrationConfig())
    assert platt_forecast.calibration["calibration_method"] == "additive"
    assert platt_forecast.calibration["sufficient_for_accas"] is True
    # ... and enables Platt scaling once n >= platt_min_samples (150), still
    # lifting the calibrated probability cleanly toward the observed rate.
    big_rows = [_record(f"p{i}", "2026-11-12T20:00:00Z", 0.7, "win") for i in range(150)]
    platt_forecast = _record("f3", "2026-11-13T02:00:00Z", 0.7, None)
    apply_profiles([platt_forecast], build_profiles(big_rows), CalibrationConfig())
    assert platt_forecast.calibration["calibration_method"] == "platt"
    assert platt_forecast.calibrated_probability > 0.7
    with pytest.raises(ValueError):
        CalibrationConfig(min_samples=200, platt_min_samples=150)


def test_diagnostic_pool_still_serialized_and_never_applied():
    insufficient = [
        _record(
            f"d{i}",
            "2026-11-12T20:00:00Z",
            0.7,
            "win",
            source="team_history_empirical",
            team_history={"sufficient_for_accas": False},
        )
        for i in range(6)
    ]
    profiles = build_profiles(insufficient)
    diag_keys = [key for key in profiles if key[-1] == "team_history_insufficient"]
    assert diag_keys and all(len(key) == 6 for key in diag_keys)
    serialized = profiles[diag_keys[0]].to_dict()
    assert serialized["pool"] == "league_prior_in_diagnostics_only"
    assert serialized["sufficient_for_accas"] is False
    assert serialized["calibration_version"] == "legacy"
    forecast = _record(
        "f1",
        "2026-11-13T02:00:00Z",
        0.7,
        None,
        source="team_history_empirical",
        team_history={"sufficient_for_accas": True},
    )
    apply_profiles([forecast], profiles, CalibrationConfig())
    assert forecast.calibration["status"] == "no_history"


def test_profile_serialization_is_deterministic():
    rows = [
        _record(f"h{i}", "2026-11-12T20:00:00Z", 0.6 + i * 0.01, "win" if i % 2 else "loss")
        for i in range(12)
    ]
    first = [p.to_dict() for _, p in sorted(build_profiles(rows).items())]
    second = [p.to_dict() for _, p in sorted(build_profiles(rows).items())]
    assert first == second


def test_renamed_identifiers_keep_every_id_and_fingerprint_hash():
    """Golden values computed before version suffixes were dropped from names.

    Only the visible prefixes changed; hashes are identical, and stored
    predictions carrying the old adapter spelling join the same segment.
    """
    from forecasting.context_adjustment import CONTEXT_SOURCE
    from forecasting.types import MODEL_VERSION

    model = HistoryModel(ForecastConfig())
    assert model.calibration_version == "team_history_empirical-cb419eb48826"
    assert model.context_calibration_version == "team_history_empirical-context-c24131a6b8d8"

    def prediction(model_version, provider="espn", name="espn-bpi", produced_by=None):
        return Prediction(
            game_id="g1", provider=provider, observed_utc="2026-11-12T10:00:00Z",
            model=name, model_version=model_version, produced_by=produced_by,
            prob_home=0.7, prob_away=0.3,
        )

    cases = [
        (prediction("adapter:espn-bpi"), "7fb3e30d878d", "130e3a2255cf"),
        (
            prediction("adapter:predixsport", "predixsport", "predixsport-nba",
                       "predixsport-nba-mature-model"),
            "b6a8758a1aa9", "4d1ffde26c22",
        ),
    ]
    for pred, provider_hash, hybrid_hash in cases:
        old_spelling = replace(pred, model_version=pred.model_version + {
            "espn": "-v1", "predixsport": "-v1"}[pred.provider])
        for candidate in (pred, old_spelling):
            assert model._prediction_calibration_version(candidate) == (
                f"provider_prediction-{provider_hash}"
            )
            assert model._prediction_calibration_version(candidate, hybrid=True) == (
                f"history_provider_hybrid-{hybrid_hash}"
            )

    def forecast_id(source, version):
        return _record("g1", "2026-11-12T20:00:00Z", 0.7, None, source=source,
                       version=version).forecast_id

    assert forecast_id(MODEL_VERSION, model.calibration_version) == "1f6d13a7e4d7f24797cb"
    assert forecast_id(CONTEXT_SOURCE, model.context_calibration_version) == (
        "826ef6f84cb6056402f3"
    )
    assert forecast_id(
        f"provider:espn+{MODEL_VERSION}", "history_provider_hybrid-130e3a2255cf"
    ) == "7c3aedc84d23510f837d"
    assert forecast_id("provider:espn", "provider_prediction-7fb3e30d878d") == (
        "3a4ad7d8398b43afd4b0"
    )
    assert forecast_id(MODEL_VERSION, None) == "7d034a43957e15a55292"


def test_history_stored_under_the_old_model_name_still_needs_team_evidence():
    from forecasting.harness import _requires_team_history

    old = "team_history_empirical" + "_v" + "1"
    assert _requires_team_history(_record("g1", "2026-11-12T20:00:00Z", 0.7, 1, source=old))
    assert _requires_team_history(
        _record("g2", "2026-11-12T20:00:00Z", 0.7, 1, source=f"provider:espn+{old}")
    )
    assert not _requires_team_history(
        _record("g3", "2026-11-12T20:00:00Z", 0.7, 1, source="provider:espn")
    )
