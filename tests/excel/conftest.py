def pytest_configure(config):
    config.addinivalue_line("markers", "slow: performance smoke tests (deselect with -m 'not slow')")
