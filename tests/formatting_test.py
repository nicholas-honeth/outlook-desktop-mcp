"""
Outlook Desktop MCP - Formatting Helper Unit Tests
===================================================
Pure-Python tests for utils/formatting.py. Unlike the other test scripts in
this directory, these need no COM bridge or running Outlook instance.
"""
import sys
from datetime import datetime, timezone

sys.path.insert(0, "src")

from outlook_desktop_mcp.utils.formatting import local_datetime_str


def log(msg):
    print(msg, file=sys.stderr, flush=True)


def test_strips_bogus_utc_tzinfo():
    """pywintypes.datetime wraps naive local time in a UTC tzinfo; we must
    strip it rather than treat the value as real UTC."""
    value = datetime(2026, 9, 10, 14, 0, 0, tzinfo=timezone.utc)
    result = local_datetime_str(value)
    assert result == "2026-09-10 14:00:00", result


def test_passes_through_naive_datetime():
    value = datetime(2026, 9, 10, 14, 0, 0)
    result = local_datetime_str(value)
    assert result == "2026-09-10 14:00:00", result


def test_none_input_returns_none():
    assert local_datetime_str(None) is None


class _FakeComDatetime:
    """Stands in for a pywintypes.datetime whose str() doesn't match stdlib
    datetime formatting (e.g. Outlook's year-4501 'no date set' sentinel)."""

    def __init__(self, text):
        self._text = text

    def __str__(self):
        return self._text

    def replace(self, **kwargs):
        return self


def test_unset_sentinel_returns_none():
    # Outlook's "no date set" sentinel is year 4501.
    value = _FakeComDatetime("01/01/4501")
    result = local_datetime_str(value, unset_sentinel="01/01/4501")
    assert result is None, result


def main():
    tests = [
        ("Strips bogus UTC tzinfo", test_strips_bogus_utc_tzinfo),
        ("Passes through naive datetime", test_passes_through_naive_datetime),
        ("None input returns None", test_none_input_returns_none),
        ("Unset sentinel returns None", test_unset_sentinel_returns_none),
    ]

    passed = 0
    for name, fn in tests:
        log(f"--- {name} ---")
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
