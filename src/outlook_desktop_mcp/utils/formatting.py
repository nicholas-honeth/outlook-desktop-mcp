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


OL_PRIVATE = 2  # OlSensitivity
SENSITIVITY_NAMES = {0: "normal", 1: "personal", 2: "private", 3: "confidential"}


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


def safe_get(item, attr: str, default=None):
    """Read a COM property, returning default if the item type lacks it.

    Inbox items are not all MailItems: meeting requests, cancellations and
    responses (MeetingItem) have no To/CC/BCC, delivery reports have no
    sender address, and so on. pywin32 raises AttributeError (or a COM
    error) for a missing property; one absent field must not make the
    whole item unreadable.
    """
    try:
        value = getattr(item, attr)
    except Exception:
        return default
    return default if value is None else value


# MessageClass prefix -> item_type reported to callers (longest match wins)
_ITEM_TYPES = (
    ("IPM.Schedule.Meeting.Request", "meeting_request"),
    ("IPM.Schedule.Meeting.Canceled", "meeting_cancellation"),
    ("IPM.Schedule.Meeting.Resp.Pos", "meeting_accepted"),
    ("IPM.Schedule.Meeting.Resp.Neg", "meeting_declined"),
    ("IPM.Schedule.Meeting.Resp.Tent", "meeting_tentative"),
    ("IPM.Schedule.Meeting.Notification", "meeting_forward_notification"),
    ("IPM.Note.Rules.OofTemplate", "auto_reply"),
    ("IPM.Note", "email"),
    ("REPORT.", "delivery_report"),
    ("IPM.Post", "post"),
    ("IPM.Sharing", "sharing_invitation"),
)


def item_type(item) -> str:
    mc = safe_get(item, "MessageClass", "") or ""
    for prefix, name in _ITEM_TYPES:
        if mc.startswith(prefix):
            return name
    return mc or "unknown"


def _recipients(item) -> dict:
    """To/CC/BCC (or required/optional/resource) from Recipients."""
    out = {1: [], 2: [], 3: []}
    recips = safe_get(item, "Recipients")
    if recips is None:
        return out
    try:
        for i in range(1, recips.Count + 1):
            r = recips.Item(i)
            name = safe_get(r, "Name", "") or ""
            addr = safe_get(r, "Address", "") or ""
            if addr and "/" in addr:  # Exchange X.500 path; try SMTP
                try:
                    addr = r.AddressEntry.GetExchangeUser().PrimarySmtpAddress or addr
                except Exception:
                    pass
            label = f"{name} <{addr}>" if addr and addr != name else name
            out.setdefault(safe_get(r, "Type", 1), []).append(label)
    except Exception:
        pass
    return out


def _meeting_info(item) -> dict | None:
    """Details of the meeting a MeetingItem refers to."""
    info = {}
    try:
        appt = item.GetAssociatedAppointment(False)
    except Exception:
        appt = None
    src = appt if appt is not None else item
    for key, attr in (("subject", "Subject"), ("location", "Location"),
                      ("organizer", "Organizer")):
        v = safe_get(src, attr)
        if v:
            info[key] = v
    for key, attr in (("start", "Start"), ("end", "End")):
        v = safe_get(src, attr)
        if v is not None:
            info[key] = local_datetime_str(v)
    if appt is None:
        # No calendar entry (e.g. a declined or deleted meeting): the
        # meeting message itself carries the times as named properties.
        _meeting_props_from_message(item, info)
    if appt is not None:
        info["is_recurring"] = bool(safe_get(appt, "IsRecurring", False))
        info["calendar_entry_id"] = safe_get(appt, "EntryID", "")
        rs = safe_get(appt, "ResponseStatus")
        if rs is not None:
            info["my_response"] = RESPONSE_NAMES.get(rs, "unknown")
    return info or None


_PSETID_APPOINTMENT = (
    "http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/"
)


def _meeting_props_from_message(item, info: dict) -> None:
    try:
        pa = item.PropertyAccessor
    except Exception:
        return
    for key, tag in (("start", "820D0040"), ("end", "820E0040")):
        if key in info:
            continue
        try:
            utc = pa.GetProperty(_PSETID_APPOINTMENT + tag)
            info[key] = local_datetime_str(pa.UTCToLocalTime(utc))
        except Exception:
            pass
    if "location" not in info:
        try:
            loc = pa.GetProperty(_PSETID_APPOINTMENT + "8208001F")
            if loc:
                info["location"] = loc
        except Exception:
            pass


def format_email_summary(item) -> dict:
    """Key fields of an inbox item (email, meeting item, report, ...)."""
    attachments = safe_get(item, "Attachments")
    count = safe_get(attachments, "Count", 0) if attachments is not None else 0
    received = safe_get(item, "ReceivedTime")
    return {
        "entry_id": item.EntryID,
        "item_type": item_type(item),
        "subject": safe_get(item, "Subject", "") or "(no subject)",
        "sender": safe_get(item, "SenderEmailAddress", "unknown"),
        "sender_name": safe_get(item, "SenderName", "unknown"),
        "received_time": local_datetime_str(received) if received is not None else None,
        "unread": bool(safe_get(item, "UnRead", False)),
        "has_attachments": bool(count > 0),
        "attachment_count": count,
    }


def format_email_full(item, body_max_length: int = 5000) -> dict:
    """Full details of an inbox item including body.

    Works for meeting requests/responses/cancellations too: they have no
    To/CC fields, so recipients come from the Recipients collection, and a
    "meeting" block describes the meeting itself.
    """
    result = format_email_summary(item)
    recips = None
    to = safe_get(item, "To")
    cc = safe_get(item, "CC")
    if to is None or cc is None:
        recips = _recipients(item)
    result["to"] = to if to is not None else "; ".join(recips[1])
    result["cc"] = cc if cc is not None else "; ".join(recips[2])
    result["bcc"] = safe_get(item, "BCC", "") or ""
    result["is_draft"] = not bool(safe_get(item, "Sent", True))
    result["body"] = truncate(safe_get(item, "Body", "") or "", body_max_length)
    result["attachments"] = _safe_attachments(item)
    categories = safe_get(item, "Categories", "")
    if categories:
        result["categories"] = categories
    if result["item_type"].startswith("meeting"):
        meeting = _meeting_info(item)
        if meeting:
            result["meeting"] = meeting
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
        "private": safe_get(item, "Sensitivity", 0) == OL_PRIVATE,
        "categories": safe_get(item, "Categories", "") or "",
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
    result["sensitivity"] = SENSITIVITY_NAMES.get(
        safe_get(item, "Sensitivity", 0), "normal")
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
        "private": safe_get(item, "Sensitivity", 0) == OL_PRIVATE,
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
