"""Helpers for extracting and formatting Outlook item data."""
import re

from outlook_desktop_mcp.utils.attachments import list_attachment_infos
from outlook_desktop_mcp.tools._folder_constants import (
    BUSY_STATUS_NAMES,
    MEETING_STATUS_NAMES,
    RESPONSE_NAMES,
    TASK_STATUS_NAMES,
    IMPORTANCE_NAMES,
)


def truncate(text: str, max_length: int = 2000) -> str:
    if len(text) <= max_length:
        return text
    return text[:max_length] + "\n... [truncated]"


def strip_html(html: str) -> str:
    text = re.sub(r"<[^>]+>", "", html)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def local_datetime_str(value, unset_sentinel: str | None = None) -> str | None:
    """Render a COM datetime as local wall-clock time.

    Outlook COM datetime properties are always naive local time, but pywin32's
    pywintypes.datetime stamps them with a UTC tzinfo, so plain str()/isoformat()
    silently appends a bogus "+00:00" and makes local time look like real UTC.
    Strip that tzinfo before stringifying so callers don't double-convert it.
    """
    if value is None:
        return None
    if unset_sentinel is not None and str(value) == unset_sentinel:
        return None
    try:
        value = value.replace(tzinfo=None)
    except AttributeError:
        pass
    return str(value)


def format_email_summary(item) -> dict:
    """Extract key fields from an Outlook MailItem into a dict."""
    return {
        "entry_id": item.EntryID,
        "subject": item.Subject or "(no subject)",
        "sender": getattr(item, "SenderEmailAddress", "unknown"),
        "sender_name": getattr(item, "SenderName", "unknown"),
        "received_time": local_datetime_str(item.ReceivedTime),
        "unread": bool(item.UnRead),
        "has_attachments": bool(item.Attachments.Count > 0),
        "attachment_count": item.Attachments.Count,
    }


def format_email_full(item, body_max_length: int = 5000) -> dict:
    """Extract full email details including body."""
    result = format_email_summary(item)
    result["to"] = item.To or ""
    result["cc"] = item.CC or ""
    result["bcc"] = getattr(item, "BCC", "") or ""
    result["is_draft"] = not bool(getattr(item, "Sent", True))
    result["body"] = truncate(item.Body or "", body_max_length)
    result["attachments"] = _safe_attachments(item)
    return result


def _safe_attachments(item) -> list:
    try:
        return list_attachment_infos(item, include_inline=False)
    except Exception:
        return []


# --- Calendar formatting ---


def format_event_summary(item) -> dict:
    """Extract key fields from an Outlook AppointmentItem."""
    return {
        "entry_id": item.EntryID,
        "subject": item.Subject or "(no subject)",
        "start": local_datetime_str(item.Start),
        "end": local_datetime_str(item.End),
        "duration": item.Duration,
        "location": item.Location or "",
        "organizer": item.Organizer or "",
        "is_recurring": bool(item.IsRecurring),
        "all_day": bool(item.AllDayEvent),
        "busy_status": BUSY_STATUS_NAMES.get(item.BusyStatus, "unknown"),
        "meeting_status": MEETING_STATUS_NAMES.get(item.MeetingStatus, "unknown"),
        "required_attendees": item.RequiredAttendees or "",
        "optional_attendees": item.OptionalAttendees or "",
    }


def _safe_response_status(item):
    """ResponseStatus only exists on MeetingItem, not AppointmentItem."""
    try:
        return item.ResponseStatus
    except Exception:
        return None


def format_event_full(item, body_max_length: int = 5000) -> dict:
    """Full event details including body."""
    result = format_event_summary(item)
    result["body"] = truncate(item.Body or "", body_max_length)
    result["reminder_set"] = bool(item.ReminderSet)
    result["reminder_minutes"] = (
        item.ReminderMinutesBeforeStart if item.ReminderSet else None
    )
    result["categories"] = item.Categories or ""
    result["attachments"] = _safe_attachments(item)
    response_status = _safe_response_status(item)
    result["response_status"] = (
        RESPONSE_NAMES.get(response_status, "unknown")
        if response_status is not None
        else "unknown"
    )
    return result


# --- Task formatting ---


def format_task_summary(item) -> dict:
    """Extract key fields from an Outlook TaskItem."""
    return {
        "entry_id": item.EntryID,
        "subject": item.Subject or "(no subject)",
        "status": TASK_STATUS_NAMES.get(item.Status, "unknown"),
        "percent_complete": item.PercentComplete,
        "due_date": local_datetime_str(item.DueDate, unset_sentinel="01/01/4501"),
        "start_date": local_datetime_str(item.StartDate, unset_sentinel="01/01/4501"),
        "importance": IMPORTANCE_NAMES.get(item.Importance, "normal"),
        "complete": bool(item.Complete),
        "categories": item.Categories or "",
        "owner": item.Owner or "",
    }


def format_task_full(item, body_max_length: int = 5000) -> dict:
    """Full task details including body."""
    result = format_task_summary(item)
    result["body"] = truncate(item.Body or "", body_max_length)
    result["reminder_set"] = bool(item.ReminderSet)
    result["date_completed"] = (
        local_datetime_str(item.DateCompleted) if item.Complete else None
    )
    return result
