"""COM error formatting."""
import logging

_logger = logging.getLogger("outlook_desktop_mcp.errors")

# Errors raised by this server's own validation; their text is written for
# the caller (e.g. "File not found: ... (tried: ...)") and is safe to return.
_USER_FACING = (FileNotFoundError, LookupError, ValueError, PermissionError)


def format_com_error(e: Exception) -> str:
    try:
        import pythoncom
        if isinstance(e, pythoncom.com_error):
            hr, msg, exc, arg = e.args
            details = exc[2] if exc and len(exc) > 2 else None
            _logger.debug("COM error detail: %s", details)
            text = f"COM Error (0x{hr & 0xFFFFFFFF:08X}): {msg}"
            if details:
                # Outlook's own description, e.g. "Cannot add the attachment"
                text += f" — {details}"
            return text
    except Exception:
        pass
    if isinstance(e, _USER_FACING):
        return f"{type(e).__name__}: {e}"
    _logger.warning("Unexpected non-COM exception: %s: %s", type(e).__name__, e)
    return "An unexpected error occurred."
