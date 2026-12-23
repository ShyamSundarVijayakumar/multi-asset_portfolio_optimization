import pandas as pd
import pytest

import src.utils as utils
from src.utils import purge_simulations, read_clean_dataframe


# Fixture: a positions-like file where A1 appears twice (a real ISIN may repeat), one simulated A1 row,
# and two rows without an ISIN
@pytest.fixture
def dummy_data(tmp_path):
    f = tmp_path / "test.csv"
    pd.DataFrame({
        'ISIN': ['A1', 'A1', 'A1', 'B2', None, None],
        'Security Name': ['Stock1', 'Stock1', 'Stock1', 'Stock2', 'Gold', 'Silver'],
        'Is_Simulation': ['False', 'True', 'False', 'False', None, None],
    }).to_csv(f, index=False)
    return f


def test_read_clean_dataframe_removes_only_simulated_rows(dummy_data):
    df = read_clean_dataframe(dummy_data)
    assert len(df) == 5                                          # only the simulated row is gone
    assert 'True' not in df['Is_Simulation'].astype(str).values
    assert df['ISIN'].value_counts()['A1'] == 2                  # a repeated ISIN is kept
    assert df['ISIN'].isna().sum() == 2                          # rows without an ISIN are kept


def test_read_clean_dataframe_missing_file(tmp_path):
    assert read_clean_dataframe(tmp_path / "missing.csv").empty


def test_purge_simulations_removes_simulated_rows(dummy_data, tmp_path, monkeypatch):
    # point the positions and mapper paths at test files, so the real data is never touched
    monkeypatch.setattr(utils, "P_PATH", dummy_data)
    monkeypatch.setattr(utils, "M_PATH", tmp_path / "missing_mapper.csv")
    assert purge_simulations() is True
    df = pd.read_csv(dummy_data)
    assert len(df) == 5 and 'Is_Simulation' not in df.columns    # the simulated row and its column are gone
    assert df['ISIN'].value_counts()['A1'] == 2


def test_purge_simulations_leaves_clean_files_untouched(tmp_path, monkeypatch):
    f = tmp_path / "mapper.csv"
    pd.DataFrame({'ISIN': ['A1', None, None], 'Security Name': ['Stock1', 'Gold', 'Silver']}).to_csv(f, index=False)
    before = (f.read_bytes(), f.stat().st_mtime_ns)
    monkeypatch.setattr(utils, "P_PATH", tmp_path / "missing_positions.csv")
    monkeypatch.setattr(utils, "M_PATH", f)
    assert purge_simulations() is False
    assert (f.read_bytes(), f.stat().st_mtime_ns) == before      # not rewritten
