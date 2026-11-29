from __future__ import annotations

import pytest

from ms365_toolkit.config.loader import PROFILE_ROOT_ENV


@pytest.fixture(autouse=True)
def _isolate_toolkit_home(
    tmp_path_factory: pytest.TempPathFactory,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Redirect the toolkit profile root to a throwaway directory for every test.

    Without this, tests that build a real MCP server and call tools write telemetry
    events (and other profile state) into the user's live
    ``~/.ms365-toolkit/profiles/default`` directory. That pollution was corrupting
    the very telemetry the project uses to drive improvements — a single test-suite
    run added ~95 fake MCP events. Setting ``MS365_TOOLKIT_HOME`` per test gives a
    hard guarantee that no test touches real profile state.
    """
    home = tmp_path_factory.mktemp("toolkit-home")
    monkeypatch.setenv(PROFILE_ROOT_ENV, str(home))
