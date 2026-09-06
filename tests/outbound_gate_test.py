"""
Outlook Desktop MCP - Outbound Send Gate Validation
====================================================
Verifies that the outbound sending gate (utils/outbound.py) actually keeps
send_email and reply_email out of the registered tool list unless
OUTLOOK_MCP_ALLOW_SEND is set, and that the draft tools are always present.

Registration happens at import time, so each case runs in its own subprocess
with its own environment.

Does not require Outlook to be running — nothing here touches COM, it only
imports the server module and inspects the tool registry.

Run: .venv\\Scripts\\python tests\\outbound_gate_test.py
"""
import os
import subprocess
import sys

SRC = os.path.join(os.path.dirname(__file__), "..", "src")

# Imports the server in-process and prints the registered tool names, one
# per line, so the parent can assert on them.
_PROBE = """
import asyncio, sys
sys.path.insert(0, %r)
from outlook_desktop_mcp.server import mcp
tools = asyncio.run(mcp.list_tools())
print("\\n".join(sorted(t.name for t in tools)))
""" % SRC


def log(msg):
    print(msg, file=sys.stderr, flush=True)


def registered_tools(allow_send_value):
    """Return the set of tool names the server registers under a given env."""
    env = dict(os.environ)
    env.pop("OUTLOOK_MCP_ALLOW_SEND", None)
    if allow_send_value is not None:
        env["OUTLOOK_MCP_ALLOW_SEND"] = allow_send_value

    proc = subprocess.run(
        [sys.executable, "-c", _PROBE],
        capture_output=True, text=True, env=env,
    )
    if proc.returncode != 0:
        raise AssertionError(
            f"probe failed (env={allow_send_value!r}):\n{proc.stderr}"
        )
    return {line.strip() for line in proc.stdout.splitlines() if line.strip()}


SEND_TOOLS = {"send_email", "reply_email"}
DRAFT_TOOLS = {"create_draft", "reply_draft"}


def test_parsing():
    """The env var parser accepts the documented truthy values and nothing else."""
    sys.path.insert(0, SRC)
    from outlook_desktop_mcp.utils.outbound import sending_allowed, ALLOW_SEND_ENV

    original = os.environ.get(ALLOW_SEND_ENV)
    try:
        for value in ("1", "true", "TRUE", "Yes", "on", " on "):
            os.environ[ALLOW_SEND_ENV] = value
            assert sending_allowed(), f"{value!r} should enable sending"
        for value in ("", "0", "false", "no", "off", "maybe", "2"):
            os.environ[ALLOW_SEND_ENV] = value
            assert not sending_allowed(), f"{value!r} should NOT enable sending"
        os.environ.pop(ALLOW_SEND_ENV, None)
        assert not sending_allowed(), "unset should NOT enable sending"
    finally:
        if original is None:
            os.environ.pop(ALLOW_SEND_ENV, None)
        else:
            os.environ[ALLOW_SEND_ENV] = original

    log("  truthy/falsey parsing and unset default all correct")


def test_default_withholds_send_tools():
    """With the var unset, the send tools must not be registered at all."""
    tools = registered_tools(None)
    leaked = SEND_TOOLS & tools
    assert not leaked, f"send tools registered despite sending being off: {leaked}"
    missing = DRAFT_TOOLS - tools
    assert not missing, f"draft tools missing: {missing}"
    log(f"  {len(tools)} tools registered; send tools absent, draft tools present")


def test_explicit_off_withholds_send_tools():
    """An explicit falsey value behaves like unset."""
    tools = registered_tools("0")
    leaked = SEND_TOOLS & tools
    assert not leaked, f"send tools registered with OUTLOOK_MCP_ALLOW_SEND=0: {leaked}"
    log("  OUTLOOK_MCP_ALLOW_SEND=0 withholds the send tools")


def test_opt_in_registers_send_tools():
    """With the var set, the send tools appear and the drafts remain."""
    tools = registered_tools("1")
    missing = SEND_TOOLS - tools
    assert not missing, f"send tools missing despite opt-in: {missing}"
    missing = DRAFT_TOOLS - tools
    assert not missing, f"draft tools missing after opt-in: {missing}"
    log(f"  {len(tools)} tools registered; both send and draft tools present")


def test_opt_in_is_the_only_difference():
    """Enabling sending must add exactly the send tools, nothing else."""
    off = registered_tools(None)
    on = registered_tools("1")
    added = on - off
    removed = off - on
    assert added == SEND_TOOLS, f"expected exactly {SEND_TOOLS} to appear, got {added}"
    assert not removed, f"enabling sending removed tools: {removed}"
    log(f"  the only difference is {sorted(added)}")


def main():
    log("=" * 60)
    log("Outlook Desktop MCP - Outbound Send Gate Validation")
    log("=" * 60)

    tests = [
        ("Env var parsing", test_parsing),
        ("Default withholds send tools", test_default_withholds_send_tools),
        ("Explicit off withholds send tools", test_explicit_off_withholds_send_tools),
        ("Opt-in registers send tools", test_opt_in_registers_send_tools),
        ("Opt-in changes nothing else", test_opt_in_is_the_only_difference),
    ]

    passed = 0
    for i, (name, fn) in enumerate(tests, start=1):
        log(f"\n--- Test {i}: {name} ---")
        try:
            fn()
            passed += 1
            log("  PASS")
        except Exception as e:
            log(f"  FAIL: {e}")

    log("")
    log("=" * 60)
    log(f"Results: {passed}/{len(tests)} passed")
    log("=" * 60)
    sys.exit(0 if passed == len(tests) else 1)


if __name__ == "__main__":
    main()
