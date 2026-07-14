"""
Sandboxed code execution for Microsoft Graph MCP.

Untrusted, LLM-written code runs in a separate `sandbox_worker.py` subprocess
under RestrictedPython. That subprocess is started with a minimal environment
and never has Graph credentials, tokens, `requests`, or `msal` available to
it - so even a full compiler/guard bypass inside the worker cannot reach
anything sensitive. The only way the worker can touch Microsoft Graph is by
sending an RPC request back to this (trusted) parent process asking for one
of a fixed, allowlisted `msgraph.*` calls; every other call name is rejected
here before it runs.
"""
import sys
import os
import json
import queue
import subprocess
import threading
import time
from typing import Any, Dict

from . import api as msgraph_api

WORKER_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sandbox_worker.py")

ALLOWED_CALLS = set(msgraph_api.__all__)


def _minimal_worker_env() -> Dict[str, str]:
    """Environment for the worker subprocess: enough to run Python, nothing
    that could leak a secret (no AZURE_* credentials, no inherited os.environ)."""
    env = {}
    for key in ("PATH", "HOME", "LANG", "LC_ALL", "SYSTEMROOT", "PYTHONIOENCODING"):
        if key in os.environ:
            env[key] = os.environ[key]
    return env


def _dispatch(name: str, args: list, kwargs: dict) -> Any:
    if name not in ALLOWED_CALLS:
        raise ValueError(f"Call to '{name}' is not an allowed Microsoft Graph operation")
    fn = getattr(msgraph_api, name)
    return fn(*args, **(kwargs or {}))


def _reader_thread(pipe, line_queue: "queue.Queue"):
    for line in iter(pipe.readline, ""):
        line_queue.put(line)
    line_queue.put(None)  # EOF sentinel


def execute_code(code: str, timeout: int = 30) -> Dict[str, Any]:
    """
    Execute Python code in an isolated, RestrictedPython-compiled subprocess.

    Args:
        code: Python code to execute (must set 'result' variable)
        timeout: Wall-clock execution timeout in seconds (enforced)

    Returns:
        Dict with result, output, or error
    """
    if not code.strip():
        return {"success": False, "error": "No code provided"}

    proc = subprocess.Popen(
        [sys.executable, WORKER_PATH],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        env=_minimal_worker_env(),
        text=True,
        bufsize=1,
    )

    try:
        proc.stdin.write(json.dumps({"code": code, "calls": sorted(ALLOWED_CALLS)}) + "\n")
        proc.stdin.flush()
    except BrokenPipeError:
        proc.wait(timeout=5)
        return {"success": False, "error": "Sandbox worker failed to start"}

    line_queue: "queue.Queue" = queue.Queue()
    reader = threading.Thread(target=_reader_thread, args=(proc.stdout, line_queue), daemon=True)
    reader.start()

    deadline = time.monotonic() + timeout
    final: Dict[str, Any] = None

    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            proc.kill()
            proc.wait(timeout=5)
            return {"success": False, "error": f"Execution timed out after {timeout}s"}

        try:
            line = line_queue.get(timeout=remaining)
        except queue.Empty:
            proc.kill()
            proc.wait(timeout=5)
            return {"success": False, "error": f"Execution timed out after {timeout}s"}

        if line is None:
            break  # worker exited without sending a 'done' message

        message = json.loads(line)
        msg_type = message.get("type")

        if msg_type == "call":
            try:
                value = _dispatch(message["name"], message.get("args", []), message.get("kwargs", {}))
                reply = {"type": "result", "value": value}
            except Exception as e:
                reply = {"type": "error", "message": str(e)}
            proc.stdin.write(json.dumps(reply, default=str) + "\n")
            proc.stdin.flush()
        elif msg_type == "done":
            final = message
            break

    proc.wait(timeout=5)

    if final is None:
        stderr = proc.stderr.read()
        return {
            "success": False,
            "error": "Sandbox worker exited unexpectedly",
            "traceback": stderr,
        }

    final.pop("type", None)
    return final
