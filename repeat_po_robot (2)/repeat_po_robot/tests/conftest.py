import pytest


@pytest.fixture(autouse=True)
def _isolated_folders(tmp_path, monkeypatch):
    """The real .env points to Windows folders; no test may create or read them."""
    monkeypatch.setenv("PO_INPUT_DIR", str(tmp_path / "input_dir"))
    monkeypatch.setenv("PO_OUTPUT_DIR", str(tmp_path / "output_dir"))
    monkeypatch.setenv("PO_LOG_DIR", str(tmp_path / "log_dir"))
