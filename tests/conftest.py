from pathlib import Path

import pytest


@pytest.fixture(autouse=True)
def mocks_folder() -> Path:
    return Path(__file__).parent / "mocks"
