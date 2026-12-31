"""End-to-end integration test inside a real pywebview WebKit window."""

from __future__ import annotations

import json
import time
from pathlib import Path

import webview

from app.api import BridgeAPI
from app.models import AppSettings
from app.paths import resource_path
from app.storage import Storage


def test_real_pywebview_full_workflow_and_500_row_paste(tmp_path: Path) -> None:
    storage = Storage(db_path=tmp_path / "ui_test.db", platform_name="darwin")
    sim_dir = tmp_path / "sim_eml"
    # Enable simulation mode in this test so test-send and campaign run end-to-end without Outlook UI prompts
    settings = storage.get_settings()
    settings.simulation_mode = True
    settings.simulation_output_dir = str(sim_dir)
    settings.min_delay_seconds = 3
    settings.max_delay_seconds = 3
    storage.save_settings(settings)

    api = BridgeAPI(storage=storage, log_path=tmp_path / "app.log", platform_name="darwin")
    observations: dict[str, object] = {}

    def run_checks(window: webview.Window) -> None:
        try:
            # Wait for bridge bootstrap
            ready_state = None
            for _ in range(40):
                ready_state = window.evaluate_js(
                    """(() => {
                        const db = document.getElementById('path-db-value')?.textContent;
                        return {
                            hasApi: Boolean(window.pywebview && window.pywebview.api),
                            title: document.getElementById('screen-title')?.textContent,
                            dbText: db,
                            simBannerVisible: !document.getElementById('simulation-banner')?.hidden,
                            hasJss: typeof window.jspreadsheet === 'function',
                            hasGridMounted: Boolean(document.querySelector('#recipients-grid-host .jss_worksheet')),
                            hasQuill: typeof window.Quill === 'function'
                        };
                    })()"""
                )
                if (
                    ready_state
                    and ready_state.get("hasApi")
                    and ready_state.get("hasGridMounted")
                    and str(tmp_path) in str(ready_state.get("dbText"))
                ):
                    break
                time.sleep(0.1)
            observations["initial"] = ready_state

            # 1. Acceptance check: paste 500 Excel rows into Jspreadsheet CE grid
            paste_res = window.evaluate_js(
                """(() => {
                    const lines = [];
                    for (let i = 0; i < 500; i++) {
                        lines.push(`user${i}@example.com\\tUpdate ${i}\\tDear\\tUser ${i}`);
                    }
                    const tsv = lines.join('\\r\\n') + '\\r\\n';
                    const ws = document.querySelector('#recipients-grid-host').spreadsheet.worksheets[0];
                    ws.updateSelectionFromCoords(0, 0, 0, 0);
                    ws.paste(0, 0, tsv);
                    return ws.getData().length;
                })()"""
            )
            time.sleep(0.3)
            observations["paste_ok"] = paste_res
            observations["stat_500"] = window.evaluate_js(
                """(() => ({
                    total: document.getElementById('stat-total').textContent,
                    valid: document.getElementById('stat-valid').textContent,
                    invalidHidden: document.getElementById('stat-invalid').hidden
                }))()"""
            )

            # 2. Shrink to 2 rows and simulate live cell edit with invalid email -> triggers onchange validation
            window.evaluate_js(
                """(() => {
                    const ws = document.querySelector('#recipients-grid-host').spreadsheet.worksheets[0];
                    ws.setData([
                        ['valid@example.com', 'Sub 1', 'Hi', 'Bad'],
                        ['alice@example.com', 'Sub 2', 'Dear', 'Alice']
                    ]);
                    ws.setValueFromCoords(0, 0, 'bad-email');
                })()"""
            )
            time.sleep(0.15)
            observations["invalid_stat"] = window.evaluate_js(
                """(() => ({
                    invalidHidden: document.getElementById('stat-invalid').hidden,
                    invalidText: document.getElementById('stat-invalid').textContent,
                    hasErrorCell: Boolean(document.querySelector('.cm-cell-error'))
                }))()"""
            )

            # Fix row 0 via cell edit so preflight passes
            window.evaluate_js(
                """(() => {
                    const ws = document.querySelector('#recipients-grid-host').spreadsheet.worksheets[0];
                    ws.setValueFromCoords(0, 0, 'bob@example.com');
                    ws.setValueFromCoords(1, 0, 'Welcome Bob');
                    ws.setValueFromCoords(3, 0, 'Bob');
                })()"""
            )
            time.sleep(0.15)

            # 3. Navigate through all 6 screens and verify zero horizontal overflow at 1100x700
            overflows: dict[str, bool] = {}
            titles: list[str] = []
            for screen in ("recipients", "compose", "review", "send", "history", "settings"):
                window.evaluate_js(f'document.querySelector(\'[data-screen="{screen}"]\').click()')
                time.sleep(0.12)
                snap = window.evaluate_js(
                    """(() => ({
                        title: document.getElementById('screen-title').textContent,
                        overflow: document.documentElement.scrollWidth > window.innerWidth
                    }))()"""
                )
                titles.append(snap["title"])
                overflows[screen] = snap["overflow"]

            observations["titles"] = titles
            observations["overflows"] = overflows

            # 4. Compose Quill body and verify Review preview + Test Send
            window.evaluate_js('document.querySelector(\'[data-screen="compose"]\').click()')
            time.sleep(0.1)
            window.evaluate_js(
                """(() => {
                    const editorEl = document.querySelector('#compose-editor');
                    const q = Quill.find(editorEl);
                    q.setText('Hello {{Name}}, welcome aboard!');
                })()"""
            )
            time.sleep(0.45)

            window.evaluate_js('document.querySelector(\'[data-screen="review"]\').click()')
            time.sleep(0.25)
            observations["review_preview"] = window.evaluate_js(
                """(() => ({
                    to: document.getElementById('preview-to').textContent,
                    subject: document.getElementById('preview-subject').textContent,
                    counter: document.getElementById('preview-counter').textContent,
                    srcdoc: document.getElementById('review-preview-frame').getAttribute('srcdoc') || '',
                    summary: document.getElementById('preflight-overall-summary').textContent
                }))()"""
            )

            # 5. Send a test email via Simulation mode in Review and verify .eml output
            window.evaluate_js(
                """(() => {
                    document.getElementById('review-test-email').value = 'tester@example.com';
                    document.getElementById('review-send-test-btn').click();
                })()"""
            )
            for _ in range(30):
                if list(sim_dir.rglob("*.eml")):
                    break
                time.sleep(0.1)
            observations["eml_files_created"] = len(list(sim_dir.rglob("*.eml")))

            # 6. Start a real simulated campaign via UI button + confirmation modal and verify Send rows table + live UI
            window.evaluate_js('document.querySelector(\'[data-screen="send"]\').click()')
            time.sleep(0.25)
            window.evaluate_js('document.getElementById("header-primary-btn").click()')
            time.sleep(0.15)
            window.evaluate_js('document.getElementById("confirm-modal-accept").click()')
            send_snap = None
            for _ in range(40):
                send_snap = window.evaluate_js(
                    """(() => ({
                        rowsCount: document.querySelectorAll('#send-rows-tbody tr').length,
                        firstRowText: document.querySelector('#send-rows-tbody tr')?.textContent || '',
                        progress: document.getElementById('send-metric-progress').textContent,
                        subtitle: document.getElementById('send-status-subtitle').textContent
                    }))()"""
                )
                if send_snap and send_snap.get("rowsCount") == 2 and "bob@example.com" in send_snap.get("firstRowText", ""):
                    break
                time.sleep(0.1)

            observations["send_table_check"] = send_snap
            api._worker.stop()
            api._worker.wait_for_finish(timeout=2.0)

            # Switch theme to dark and verify SQLite persistence
            window.evaluate_js('document.querySelector(\'[data-screen="settings"]\').click()')
            time.sleep(0.1)
            window.evaluate_js('document.querySelector(\'[data-theme-choice="dark"]\').click()')
            for _ in range(20):
                if storage.get_settings().theme == "dark":
                    break
                time.sleep(0.05)

            observations["dark_attr"] = window.evaluate_js(
                "document.documentElement.getAttribute('data-theme')"
            )
            observations["persisted_settings"] = storage.get_settings().to_dict()
        finally:
            window.destroy()

    win = webview.create_window(
        title="CutomMail Test",
        url=str(resource_path("ui", "index.html")),
        js_api=api,
        width=1100,
        height=700,
        min_size=(1100, 700),
        hidden=True,
    )
    api._set_window(win)
    webview.start(run_checks, win, http_server=True)

    assert observations["initial"]["hasApi"] is True
    assert observations["initial"]["hasJss"] is True
    assert observations["initial"]["hasQuill"] is True
    assert observations["initial"]["simBannerVisible"] is True

    assert observations["paste_ok"] >= 500
    assert observations["stat_500"]["total"] == "500 active rows"
    assert observations["stat_500"]["valid"] == "500 valid"
    assert observations["stat_500"]["invalidHidden"] is True
    assert observations["eml_files_created"] == 1

    assert observations["invalid_stat"]["invalidHidden"] is False
    assert "1 invalid" in observations["invalid_stat"]["invalidText"]
    assert observations["invalid_stat"]["hasErrorCell"] is True

    assert observations["titles"] == ["Recipients", "Compose", "Review", "Send", "History", "Settings"]
    assert all(not has_overflow for has_overflow in observations["overflows"].values()), json.dumps(
        observations["overflows"]
    )

    assert observations["review_preview"]["to"] == "bob@example.com"
    assert observations["review_preview"]["subject"] == "Welcome Bob"
    assert observations["review_preview"]["counter"] == "1 / 2"
    assert "Hello Bob, welcome aboard!" in observations["review_preview"]["srcdoc"]
    assert "passed" in observations["review_preview"]["summary"].lower()

    assert observations["dark_attr"] == "dark"
    assert observations["persisted_settings"]["theme"] == "dark"
    assert observations["send_table_check"]["rowsCount"] == 2
    assert "bob@example.com" in observations["send_table_check"]["firstRowText"]
