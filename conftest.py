import pytest


def pytest_configure(config: pytest.Config) -> None:
    config.addinivalue_line(
        "markers",
        "network: marks tests that make real network requests (deselect with -m 'not network')",
    )
