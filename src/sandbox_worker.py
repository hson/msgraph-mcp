#!/usr/bin/env python3
"""
Subprocess entry point for sandboxed code execution.

Runs untrusted, LLM-written Python under RestrictedPython. This process is
started with a minimal environment and never imports the Graph API client,
`requests`, or `msal` - it has no credentials and no path to acquire any.
The only way it can reach Microsoft Graph data is by asking the parent
process (over the stdin/stdout JSON-line protocol below) to make one of a
fixed set of allowed calls; the parent validates the call name against an
allowlist before executing it.

Protocol (newline-delimited JSON):
  parent -> worker (stdin, once):  {"code": str, "calls": [str, ...]}
  worker -> parent (stdout):       {"type": "call", "name": str, "args": [...], "kwargs": {...}}
  parent -> worker (stdin):        {"type": "result", "value": ...} | {"type": "error", "message": str}
  worker -> parent (stdout, once, final):
      {"type": "done", "success": bool, "result": ..., "output": str, "error": str, "traceback": str}
"""
import sys
import json
import re
import traceback
from datetime import datetime, timedelta

from RestrictedPython import compile_restricted, safe_globals
from RestrictedPython.Eval import default_guarded_getitem, default_guarded_getiter
from RestrictedPython.Guards import (
    full_write_guard,
    guarded_iter_unpack_sequence,
    guarded_unpack_sequence,
)
from RestrictedPython.PrintCollector import PrintCollector


def _apply_resource_limits():
    """Best-effort CPU/memory backstop. Not the security boundary - the
    process isolation and RPC allowlist are. Safe to skip if unsupported."""
    try:
        import resource

        resource.setrlimit(resource.RLIMIT_CPU, (60, 60))
        mem_bytes = 512 * 1024 * 1024
        resource.setrlimit(resource.RLIMIT_AS, (mem_bytes, mem_bytes))
    except Exception:
        pass


class RPCError(Exception):
    pass


def _rpc_call(name, args, kwargs):
    """Ask the parent process to perform an allowed msgraph.* call."""
    request = {"type": "call", "name": name, "args": args, "kwargs": kwargs}
    sys.stdout.write(json.dumps(request, default=str) + "\n")
    sys.stdout.flush()

    line = sys.stdin.readline()
    if not line:
        raise RPCError("Parent process closed the connection")

    response = json.loads(line)
    if response.get("type") == "error":
        raise RPCError(response.get("message", "Unknown RPC error"))
    return response.get("value")


def _make_proxy_method(name):
    def method(*args, **kwargs):
        return _rpc_call(name, list(args), kwargs)

    return method


class _GraphProxy:
    """Exposed to sandboxed code as the 'msgraph' module stand-in."""


def _build_msgraph_proxy(allowed_calls):
    proxy = _GraphProxy()
    for name in allowed_calls:
        setattr(proxy, name, _make_proxy_method(name))
    return proxy


def run(code: str, allowed_calls) -> dict:
    restricted_globals = dict(safe_globals)
    restricted_globals["__builtins__"] = dict(safe_globals["__builtins__"])
    restricted_globals.update(
        {
            "_getitem_": default_guarded_getitem,
            "_getiter_": default_guarded_getiter,
            "_write_": full_write_guard,
            "_print_": PrintCollector,
            "_iter_unpack_sequence_": guarded_iter_unpack_sequence,
            "_unpack_sequence_": guarded_unpack_sequence,
            "_inplacevar_": _inplacevar,
            "msgraph": _build_msgraph_proxy(allowed_calls),
            "json": json,
            "re": re,
            "datetime": datetime,
            "timedelta": timedelta,
        }
    )
    restricted_locals = {}

    try:
        byte_code = compile_restricted(code, "<sandboxed_code>", "exec")
    except SyntaxError as e:
        return {"success": False, "error": str(e)}

    try:
        exec(byte_code, restricted_globals, restricted_locals)
    except RPCError as e:
        return {"success": False, "error": f"Graph call rejected: {e}"}
    except Exception as e:
        return {"success": False, "error": str(e), "traceback": traceback.format_exc()}

    response = {"success": True}

    result = restricted_locals.get("result")
    if result is not None:
        response["result"] = result if isinstance(result, (dict, list)) else str(result)

    print_collector = restricted_locals.get("_print")
    if print_collector is not None:
        output = print_collector()
        if output:
            response["output"] = output

    return response


_INPLACE_OPS = {
    "+=": lambda x, y: x + y,
    "-=": lambda x, y: x - y,
    "*=": lambda x, y: x * y,
    "/=": lambda x, y: x / y,
    "//=": lambda x, y: x // y,
    "%=": lambda x, y: x % y,
    "**=": lambda x, y: x ** y,
    "<<=": lambda x, y: x << y,
    ">>=": lambda x, y: x >> y,
    "&=": lambda x, y: x & y,
    "^=": lambda x, y: x ^ y,
    "|=": lambda x, y: x | y,
}


def _inplacevar(op, x, y):
    try:
        return _INPLACE_OPS[op](x, y)
    except KeyError:
        raise TypeError(f"Unsupported augmented assignment operator: {op}")


def main():
    request_line = sys.stdin.readline()
    if not request_line:
        return

    request = json.loads(request_line)
    _apply_resource_limits()
    result = run(request["code"], request.get("calls", []))
    sys.stdout.write(json.dumps({"type": "done", **result}, default=str) + "\n")
    sys.stdout.flush()


if __name__ == "__main__":
    main()
