import sys
from pathlib import Path

import pytest
import requests

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))


def _network_blocked(*args, **kwargs):
    raise RuntimeError("Network access is blocked in tests: requests.post was called.")


@pytest.fixture(autouse=True)
def block_network(monkeypatch):
    """Make sure no test reaches the real Claude API."""
    monkeypatch.setattr(requests, "post", _network_blocked)
