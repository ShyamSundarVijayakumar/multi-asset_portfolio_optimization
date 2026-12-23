"""ETF update status: which ETFs need an update, the reminder for old holdings files, and that only those ETFs
are updated (process_universal_etf replaced, so nothing is downloaded)."""
import os
import time

import pytest

import src.data.ETF_holdings_enriched as etf


def write(path, days_ago):
    """A file dated `days_ago` days back."""
    path.write_text("x")
    moment = time.time() - days_ago * 86400
    os.utime(path, (moment, moment))


@pytest.fixture
def registry(tmp_path):
    """Five ETFs: up to date, new holdings file, never updated, holdings file missing, manual map changed."""
    def entry(name, holdings_age, enriched_age, map_age=None):
        files = {key: tmp_path / f"{name}_{key}.csv" for key in ('input', 'output', 'map')}
        for key, age in (('input', holdings_age), ('output', enriched_age), ('map', map_age)):
            if age is not None:
                write(files[key], age)
        return {'config': {'index_name': name}, 'input': files['input'], 'output': files['output'],
                'map': files['map'] if map_age is not None else None}
    old = etf.ETF_REMINDER_DAYS
    return {
        '1': entry("Kept", old + 30, old + 10),    # holdings file too old, but unchanged since the last update
        '2': entry("New", 1, 30),
        '3': entry("Never", 5, None),
        '4': entry("Missing", None, 10),
        '5': entry("Mapped", 40, 20, map_age=2),
    }


def fake_process(updated, fail=None):
    """Stands in for process_universal_etf: notes the ETF and writes its enriched file, or fails for `fail`."""
    def process(input_path, output_path, map_path, config):
        if config['index_name'] == fail:
            raise ConnectionError("no connection")
        updated.append(config['index_name'])
        output_path.write_text("enriched")
    return process


def test_status(registry):
    status = etf.etf_update_status(registry)
    assert list(status['Status']) == ["Up to date", "New holdings file", "Not updated yet",
                                      "Holdings file not found", "Manual map changed"]
    assert list(status['Needs update']) == [False, True, True, False, True]
    assert list(status['Download new file']) == [True, False, False, False, False]
    assert status['Last update'][2] is None and status['Holdings file date'][3] is None


def test_updates_only_changed_etfs(registry, monkeypatch):
    updated = []
    monkeypatch.setattr(etf, "process_universal_etf", fake_process(updated))
    etf.update_etfs(registry)
    assert updated == ["New", "Never", "Mapped"]
    assert not etf.etf_update_status(registry)['Needs update'].any()    # their enriched files are now newer
    updated.clear()
    etf.update_etfs(registry, update_all=True)
    assert updated == ["Kept", "New", "Never", "Mapped"]                 # a missing holdings file is never read


def test_failed_update_does_not_stop_the_others(registry, monkeypatch, capsys):
    updated = []
    monkeypatch.setattr(etf, "process_universal_etf", fake_process(updated, fail="New"))
    etf.update_etfs(registry)
    assert updated == ["Never", "Mapped"]
    assert "ETF 2 (New): update failed (ConnectionError: no connection)" in capsys.readouterr().out
    assert etf.etf_update_status(registry)['Needs update'][1]           # tried again on the next run
