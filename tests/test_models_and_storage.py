"""Phase 1 tests for models, SQLite storage, and pywebview BridgeAPI."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

from app.api import BridgeAPI
from app.models import AppSettings, VALID_SCREENS, is_simulation_forced
from app.storage import Storage


def test_simulation_forced_by_platform() -> None:
    assert is_simulation_forced("darwin") is False
    assert is_simulation_forced("win32") is False
    assert is_simulation_forced("linux") is True


def test_app_runs_without_pywin32_imported() -> None:
    assert "win32com" not in sys.modules
    assert "pythoncom" not in sys.modules


def test_settings_validation_rejects_under_3_seconds() -> None:
    current = AppSettings.defaults("darwin")
    candidate, errors = AppSettings.from_payload(
        {"min_delay_seconds": 2, "max_delay_seconds": 10},
        current=current,
        platform_name="darwin",
    )
    assert "min_delay_seconds" in errors
    assert "3 seconds" in errors["min_delay_seconds"]
    assert candidate.min_delay_seconds == 2


def test_settings_validation_rejects_max_below_min() -> None:
    current = AppSettings.defaults("win32")
    _, errors = AppSettings.from_payload(
        {"min_delay_seconds": 30, "max_delay_seconds": 15},
        current=current,
        platform_name="win32",
    )
    assert "max_delay_seconds" in errors


def test_settings_validation_rejects_non_numeric_and_bounds() -> None:
    current = AppSettings.defaults("darwin")
    _, errors = AppSettings.from_payload(
        {
            "min_delay_seconds": "abc",
            "batch_size": 0,
            "batch_pause_minutes": -1,
            "daily_cap": 0,
            "attachment_warn_mb": 999,
            "theme": "neon",
        },
        current=current,
        platform_name="darwin",
    )
    assert set(errors.keys()) == {
        "min_delay_seconds",
        "batch_size",
        "batch_pause_minutes",
        "daily_cap",
        "attachment_warn_mb",
        "theme",
    }


def test_storage_persists_settings_and_last_screen(tmp_path: Path) -> None:
    db_path = tmp_path / "cutommail.db"
    sim_dir = tmp_path / "sim_out"

    store = Storage(db_path=db_path, platform_name="darwin")
    defaults = store.get_settings()
    assert defaults.theme == "system"
    assert defaults.simulation_mode is False
    assert store.get_last_screen() == "recipients"

    updated, errors = AppSettings.from_payload(
        {
            "theme": "dark",
            "simulation_mode": True,
            "simulation_output_dir": str(sim_dir),
            "min_delay_seconds": 12,
            "max_delay_seconds": 30,
            "daily_cap": 200,
        },
        current=defaults,
        platform_name="darwin",
    )
    assert not errors
    store.save_settings(updated)
    store.set_last_screen("settings")

    # Re-open storage to confirm persistence on disk
    reopened = Storage(db_path=db_path, platform_name="darwin")
    loaded = reopened.get_settings()
    assert loaded.theme == "dark"
    assert loaded.simulation_mode is True
    assert loaded.simulation_output_dir == str(sim_dir.resolve())
    assert sim_dir.exists()
    assert loaded.min_delay_seconds == 12
    assert loaded.max_delay_seconds == 30
    assert loaded.daily_cap == 200
    assert reopened.get_last_screen() == "settings"

    reset = reopened.reset_settings()
    assert reset.theme == "system"
    assert reset.simulation_mode is False
    assert reset.min_delay_seconds == 20


def test_storage_linux_forces_simulation_mode(tmp_path: Path) -> None:
    db_path = tmp_path / "linux.db"
    store = Storage(db_path=db_path, platform_name="linux")
    assert store.get_settings().simulation_mode is True

    sim_off, errors = AppSettings.from_payload(
        {"simulation_mode": False, "simulation_output_dir": str(tmp_path / "eml")},
        current=store.get_settings(),
        platform_name="linux",
    )
    assert not errors
    assert sim_off.simulation_mode is True


def test_storage_windows_allows_disabling_simulation(tmp_path: Path) -> None:
    db_path = tmp_path / "win.db"
    store = Storage(db_path=db_path, platform_name="win32")
    assert store.get_settings().simulation_mode is False

    sim_on, errors = AppSettings.from_payload(
        {"simulation_mode": True, "simulation_output_dir": str(tmp_path / "eml")},
        current=store.get_settings(),
        platform_name="win32",
    )
    assert not errors
    store.save_settings(sim_on)
    assert store.get_settings().simulation_mode is True


def test_storage_rejects_invalid_screen(tmp_path: Path) -> None:
    store = Storage(db_path=tmp_path / "s.db", platform_name="darwin")
    with pytest.raises(ValueError):
        store.set_last_screen("unknown_tab")


def test_bridge_api_bootstrap_update_and_screen_navigation(tmp_path: Path) -> None:
    db_path = tmp_path / "bridge.db"
    log_path = tmp_path / "logs" / "cutommail.log"
    store = Storage(db_path=db_path, platform_name="darwin")
    api = BridgeAPI(storage=store, log_path=log_path, platform_name="darwin")

    # Verify private attributes are hidden from pywebview introspection
    public_attrs = [name for name in dir(api) if not name.startswith("_")]
    assert "storage" not in public_attrs
    assert "window" not in public_attrs

    boot = api.get_app_bootstrap()
    assert boot["ok"] is True
    assert boot["platform"]["simulation_forced"] is False
    assert boot["settings"]["simulation_mode"] is False

    bad = api.update_settings({"min_delay_seconds": 1})
    assert bad["ok"] is False
    assert "min_delay_seconds" in bad["errors"]

    ok = api.update_settings({"theme": "light", "min_delay_seconds": 10, "max_delay_seconds": 25})
    assert ok["ok"] is True
    assert ok["settings"]["theme"] == "light"
    assert ok["settings"]["min_delay_seconds"] == 10

    for screen in VALID_SCREENS:
        res = api.set_active_screen(screen)
        assert res == {"ok": True, "screen": screen}
    assert store.get_last_screen() == "settings"
    assert api.set_active_screen("invalid")["ok"] is False
