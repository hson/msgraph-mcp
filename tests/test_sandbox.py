"""
Tests for the process-isolated sandbox (src/sandbox.py + src/sandbox_worker.py).

These codify the manual verification done when the exec()-with-restricted-
builtins sandbox was replaced: that specific escape techniques which used to
reach os/requests/msal/credentials are blocked, that only allow-listed
msgraph.* calls can be made, that the timeout is enforced, and that the
worker subprocess never receives Azure secrets.
"""
import os

import pytest

from src import api
from src.sandbox import _dispatch, _minimal_worker_env, execute_code


ESCAPE_ATTEMPTS = [
    "result = ().__class__.__bases__[0].__subclasses__()",
    "result = msgraph.test_connection.__globals__",
    "import os\nresult = os.getcwd()",
    "import subprocess\nresult = subprocess.run(['id'])",
]


@pytest.mark.parametrize("code", ESCAPE_ATTEMPTS)
def test_known_escapes_are_blocked(code):
    result = execute_code(code, timeout=10)
    assert result["success"] is False


def test_disallowed_call_name_rejected():
    with pytest.raises(ValueError):
        _dispatch("os_system", [], {})


def test_timeout_is_enforced():
    result = execute_code("while True:\n    pass", timeout=2)
    assert result["success"] is False
    assert "timed out" in result["error"]


def test_worker_env_excludes_azure_secrets(monkeypatch):
    monkeypatch.setenv("AZURE_CLIENT_ID", "fake-id")
    monkeypatch.setenv("AZURE_TENANT_ID", "fake-tenant")
    monkeypatch.setenv("AZURE_CLIENT_SECRET", "super-secret-value")

    env = _minimal_worker_env()

    assert not any("AZURE" in key or "SECRET" in key for key in env)


def test_legitimate_call_round_trips_through_rpc(monkeypatch):
    monkeypatch.setattr(api, "test_connection", lambda: {"success": True, "organization": "Contoso"})

    result = execute_code("result = msgraph.test_connection()", timeout=10)

    assert result["success"] is True
    assert result["result"] == {"success": True, "organization": "Contoso"}


def test_print_and_result_are_both_captured():
    code = (
        "total = 0\n"
        "for i in [1, 2, 3]:\n"
        "    total += i\n"
        "print('done')\n"
        "result = {'total': total}\n"
    )
    result = execute_code(code, timeout=10)

    assert result["success"] is True
    assert result["result"] == {"total": 6}
    assert result["output"] == "done\n"


def test_empty_code_is_rejected():
    result = execute_code("   ", timeout=10)
    assert result["success"] is False
    assert "No code provided" in result["error"]
