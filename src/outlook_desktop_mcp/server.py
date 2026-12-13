"""
Outlook Desktop MCP Server
===========================
Exposes Microsoft Outlook Desktop (Classic) as an MCP server over stdio.
Uses COM automation — no Microsoft Graph, no Entra app registration.
Just run this on Windows with Outlook open and you have a full email MCP server.

Entry point: python -m outlook_desktop_mcp.server
"""
import sys
import json
import logging
import re

from mcp.server.fastmcp import FastMCP

from outlook_desktop_mcp.com_bridge import OutlookBridge
from datetime import datetime, timedelta

import os

from outlook_desktop_mcp.tools._folder_constants import (
    FOLDER_NAME_TO_ENUM,
    OL_MAIL_ITEM,
    OL_APPOINTMENT_ITEM,
    OL_FOLDER_CALENDAR,
    OL_FOLDER_TASKS,
    OL_MEETING,
    OL_MEETING_CANCELED,
    OL_MEETING_RECEIVED,
    OL_NON_MEETING,
    OL_RESPONSE_TENTATIVE,
    OL_RESPONSE_ACCEPTED,
    OL_RESPONSE_DECLINED,
    OL_REQUIRED,
    OL_OPTIONAL,
    OL_TASK_ITEM,
    OL_TASK_COMPLETE,
    TASK_STATUS_NAMES,
    IMPORTANCE_NAMES,
)
from outlook_desktop_mcp.utils.formatting import (
    format_email_summary,
    format_email_full,
    format_event_summary,
    format_event_full,
    format_task_summary,
    format_task_full,
    local_datetime_str,
)
from outlook_desktop_mcp.utils.errors import format_com_error
from outlook_desktop_mcp.utils.compose import (
    append_user_content,
    content_to_fragment,
    insert_user_content,
    remove_signature,
    replace_user_content,
    user_text_preview,
)
from outlook_desktop_mcp.utils.attachments import (
    OL_BY_REFERENCE,
    add_files,
    find_attachment,
    list_attachment_infos,
    remove_attachments as _remove_attachment_specs,
    resolve_windows_path,
    to_wsl_path,
    unique_path,
)
from outlook_desktop_mcp.utils.outbound import (
    ALLOW_SEND_ENV,
    sending_allowed,
    sending_disabled_message,
)

# --- Logging (all to stderr, stdout is reserved for MCP JSON-RPC) ---

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(name)s] %(levelname)s: %(message)s",
    stream=sys.stderr,
)
logger = logging.getLogger("outlook_desktop_mcp")


# --- Security helpers ---

def _safe_dasl(query: str) -> str:
    """Sanitize a string for use in a DASL LIKE filter value.
    Escapes SQL wildcards (% and _) so user input is treated as literals,
    then escapes quote characters required by DASL syntax.
    """
    query = query.replace("%", "[%]").replace("_", "[_]")
    return query.replace("'", "''").replace('"', '""')


# Outlook item Class constants (olObjectClass — distinct from olItemType used in CreateItem)
_OL_CLASS_MAIL = 43
_OL_CLASS_APPOINTMENT = 26
_OL_CLASS_TASK = 48


# Inbox items that behave like messages: mail, post, delivery report,
# meeting request/cancellation/responses (53-57), sharing invitation,
# meeting forward notification.
_MESSAGE_CLASSES = frozenset({43, 45, 46, 53, 54, 55, 56, 57, 104, 181})
# Of those, the ones Outlook can reply to.
_REPLYABLE_CLASSES = frozenset({43, 45, 53, 54, 55, 56, 57})


def _check_item_class(item, expected_class, label: str) -> str | None:
    """Return an error string if item is the wrong type, else None.

    expected_class is one olObjectClass value or a set of them.
    """
    allowed = expected_class if isinstance(expected_class, (set, frozenset)) \
        else {expected_class}
    if item.Class not in allowed:
        return f"Error: Entry ID does not refer to a {label}."
    return None


# --- MCP Server ---

_SENDING_NOTE = (
    "Outbound sending is ENABLED on this server: send_email and reply_email "
    "deliver immediately and cannot be recalled. Prefer create_draft and "
    "reply_draft unless the user has explicitly asked you to send.\n\n"
) if sending_allowed() else (
    "Outbound sending is DISABLED on this server. There is no tool here that "
    "can put a message in front of another person: compose with create_draft "
    "and reply_draft, which save to the user's Drafts folder for them to "
    "review and send. Meeting invitations are saved unsent, and cancelling or "
    "responding to a meeting is refused. This is deliberate — do not look for "
    "a way around it; tell the user to act in Outlook instead.\n\n"
)

mcp = FastMCP(
    "outlook-desktop-mcp",
    instructions=(
        "This MCP server gives you full access to Microsoft Outlook Desktop on "
        "Windows via COM automation. It can draft emails, read inbox messages, "
        "search across folders, mark messages as read/unread, move messages "
        "between folders (including archive), reply to emails, and list the "
        "complete folder hierarchy.\n\n"
        + _SENDING_NOTE +
        "All operations use the locally authenticated Outlook profile — no "
        "Microsoft Graph API, no Entra app registration, no OAuth tokens needed. "
        "The user's existing Outlook session handles all authentication.\n\n"
        "PREREQUISITE: Outlook Desktop (Classic) must be running. The new/modern "
        "Outlook (olk.exe) is NOT supported — only the classic OUTLOOK.EXE.\n\n"
        "AVAILABLE TOOL CATEGORIES:\n"
        "- Email: draft, list, read, search, reply, mark read/unread, move, attachments\n"
        "- Drafts: create_draft and reply_draft write the message in the user's "
        "own compose font and add their default signature automatically — pass "
        "plain `body` text (or simple `html_body`) WITHOUT a greeting-signature "
        "block or font styling of your own. They return the draft's entry_id: "
        "use update_draft with it to change recipients, subject or text, or to "
        "add/remove attachments, instead of creating a second draft\n"
        "- Attachments: create_draft, reply_draft, update_draft, create_event, "
        "create_meeting, update_event and create_task take `attachments`, a "
        "list of file paths (Windows paths, or WSL paths like /mnt/c/... or "
        "/home/...). add_attachments / remove_attachment work on any draft, "
        "event or task; list_attachments / save_attachment read them from "
        "any item\n"
        "- Calendar: list calendars, list events, create appointments/meetings, "
        "update, delete, respond to invites, search events. Secondary calendars "
        "(e.g. a personal one alongside the work calendar) are supported — "
        "list_calendars shows the names, and list_events/search_events take a "
        "`calendar` argument, defaulting to the main calendar\n"
        "- Private events and colour categories: create_event, "
        "create_meeting, update_event and create_task take `private` "
        "(others sharing the calendar see only 'busy') and `categories` "
        "(existing names from list_categories, e.g. 'Teaching', 'Lab'); "
        "list_events/search_events filter by `category`\n"
        "- Tasks: create, list, complete, update, delete to-do items\n"
        "- Categories: list and set color categories on any item\n"
        "- Rules: list and manage mail rules\n"
        "- Out of Office: check auto-reply status\n"
        "- Folders: list folder hierarchy with item counts"
    ),
)

bridge = OutlookBridge()


def _outbound_tool():
    """Register a tool only when outbound sending is enabled.

    When sending is disabled the function is left undecorated, so it never
    reaches the MCP tool list and cannot be called at all. See utils.outbound.
    """
    def decorator(fn):
        if sending_allowed():
            return mcp.tool()(fn)
        logger.info(
            "Outbound sending disabled (%s not set): tool '%s' not registered",
            ALLOW_SEND_ENV, fn.__name__,
        )
        return fn
    return decorator


# --- Helpers: items, accounts, composing ---

OL_FORMAT_PLAIN = 1
OL_FORMAT_HTML = 2
OL_SAVE = 0


def _get_item(namespace, entry_id: str, account: str = ""):
    """GetItemFromID, scoped to an account's store when one is given."""
    if account:
        store = _require_store(namespace, account)
        return namespace.GetItemFromID(entry_id, store.StoreID)
    return namespace.GetItemFromID(entry_id)


def _set_sending_account(outlook, item, store) -> None:
    for acc in outlook.Session.Accounts:
        if acc.DeliveryStore.StoreID == store.StoreID:
            item._oleobj_.Invoke(*(64209, 0, 8, 0, acc))  # SendUsingAccount
            return


def _compose_body(mail, body: str = "", html_body: str = "",
                  signature: bool = True):
    """Fill a new or reply message the way Outlook would.

    Opening the (hidden) inspector makes Outlook build the body from the
    user's stationery: the "new mail"/"reply" font as the MsoNormal style,
    the account's default signature, and for replies the quoted thread. The
    caller's text goes in on top as MsoNormal paragraphs, so it renders in
    the user's font. Returns the inspector so the caller can close it once
    the item is saved.
    """
    insp = mail.GetInspector
    if mail.BodyFormat != OL_FORMAT_HTML and not html_body:
        # User composes in plain text: keep it plain.
        # New message: Body holds only the signature. Reply: signature (if
        # any) plus the quoted thread, which is always kept.
        existing = (mail.Body or "") if signature else ""
        joined = body
        if existing.strip():
            joined = body.rstrip() + "\r\n\r\n" + existing.lstrip("\r\n")
        mail.Body = joined
        return insp
    if mail.BodyFormat != OL_FORMAT_HTML:
        mail.BodyFormat = OL_FORMAT_HTML
    html = mail.HTMLBody
    if not signature:
        html = remove_signature(html)
    mail.HTMLBody = insert_user_content(html, content_to_fragment(body, html_body))
    return insp


def _close_inspector(insp) -> None:
    try:
        insp.Close(OL_SAVE)
    except Exception:
        pass


def _draft_summary(mail, status: str, **extra) -> str:
    try:
        html = mail.HTMLBody if mail.BodyFormat == OL_FORMAT_HTML else ""
    except Exception:
        html = ""
    preview = user_text_preview(html) if html else (mail.Body or "")[:400]
    result = {
        "status": status,
        "entry_id": mail.EntryID,
        "subject": mail.Subject or "",
        "to": mail.To or "",
        "cc": mail.CC or "",
        "bcc": mail.BCC or "",
        "body_format": "html" if html else "plain",
        "signature_included": "_MailAutoSig" in html,
        "attachments": list_attachment_infos(mail, include_inline=False),
        "body_preview": preview,
        "note": "Saved to Drafts, not sent. Use update_draft with this "
                "entry_id to change it.",
    }
    result.update(extra)
    return json.dumps(result, indent=2, default=str)


def _check_editable_attachment_target(item) -> str | None:
    """Only drafts, appointments/meetings and tasks may get attachments."""
    cls = item.Class
    if cls == _OL_CLASS_MAIL:
        if item.Sent:
            return ("Error: this is a sent or received email; attachments can "
                    "only be changed on drafts.")
        return None
    if cls in (_OL_CLASS_APPOINTMENT, _OL_CLASS_TASK):
        return None
    return "Error: attachments can only be changed on drafts, events and tasks."


# --- Helpers: private flag and categories ---

OL_SENSITIVITY_NORMAL = 0
OL_SENSITIVITY_PRIVATE = 2

_CATEGORY_COLOR_NAMES = {
    0: "none", 1: "red", 2: "orange", 3: "peach", 4: "yellow", 5: "green",
    6: "teal", 7: "olive", 8: "blue", 9: "purple", 10: "maroon",
    11: "steel", 12: "dark steel", 13: "gray", 14: "dark gray", 15: "black",
    16: "dark red", 17: "dark orange", 18: "dark peach", 19: "dark yellow",
    20: "dark green", 21: "dark teal", 22: "dark olive", 23: "dark blue",
    24: "dark purple", 25: "dark maroon",
}


def _list_separator() -> str:
    """Windows list separator: Outlook joins multiple categories with it."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Control Panel\International") as k:
            sep = winreg.QueryValueEx(k, "sList")[0]
            return sep or ","
    except Exception:
        return ","


def _split_categories(value) -> list[str]:
    if value is None:
        return []
    parts = value if isinstance(value, (list, tuple)) else [value]
    seps = {",", ";", _list_separator()}
    pattern = "|".join(re.escape(x) for x in seps)
    out = []
    for part in parts:
        for name in re.split(pattern, str(part)):
            name = name.strip()
            if name:
                out.append(name)
    return out


def _resolve_categories(namespace, value) -> str:
    """Validate category names against Outlook's list; return the string
    to store (canonical names, joined with the list separator)."""
    names = _split_categories(value)
    if not names:
        return ""
    master = {}
    for i in range(1, namespace.Categories.Count + 1):
        cat = namespace.Categories.Item(i)
        master[cat.Name.lower()] = cat.Name
    unknown = [n for n in names if n.lower() not in master]
    if unknown:
        raise ValueError(
            f"Unknown categor{'y' if len(unknown) == 1 else 'ies'}: "
            f"{', '.join(unknown)}. Available: {', '.join(master.values())}. "
            "Use one of these (list_categories shows their colours); new "
            "categories are created in Outlook."
        )
    canonical = []
    for n in names:
        c = master[n.lower()]
        if c not in canonical:
            canonical.append(c)
    return (_list_separator() + " ").join(canonical)


def _apply_private_and_categories(namespace, item, private=None, categories=None):
    """Set Sensitivity / Categories when given (None = leave unchanged)."""
    if private is not None:
        item.Sensitivity = (OL_SENSITIVITY_PRIVATE if private
                            else OL_SENSITIVITY_NORMAL)
    if categories is not None:
        item.Categories = _resolve_categories(namespace, categories)


OL_MEETING_RECEIVED_AND_CANCELED = 7
_PID_LID_FINVITED = (
    "http://schemas.microsoft.com/mapi/id/"
    "{00062002-0000-0000-C000-000000000046}/8229000B"
)


def _invitations_sent(appt) -> bool:
    """True once a meeting request has gone out for this appointment."""
    try:
        return bool(appt.PropertyAccessor.GetProperty(_PID_LID_FINVITED))
    except Exception:
        return True  # unknown: assume sent, the safe side


def _split_addresses(value: str) -> list[str]:
    return [a.strip() for a in re.split(r"[;,\n]", value or "") if a.strip()]


def _recipient_matches(recip, spec: str) -> bool:
    spec = spec.lower()
    cands = {(recip.Name or "").lower(), (recip.Address or "").lower()}
    try:
        smtp = recip.AddressEntry.GetExchangeUser().PrimarySmtpAddress
        cands.add((smtp or "").lower())
    except Exception:
        pass
    return spec in cands


def _has_category(item, wanted: str) -> bool:
    if not wanted:
        return True
    have = {c.lower() for c in _split_categories(getattr(item, "Categories", "") or "")}
    return any(w.lower() in have for w in _split_categories(wanted))


# --- Helper: resolve store by account name ---

def _resolve_store(namespace, account: str = ""):
    """Resolve an account name to an Outlook Store object.

    If account is empty, returns DefaultStore.
    Otherwise does a case-insensitive substring match on Store.DisplayName.
    """
    if not account:
        return namespace.DefaultStore

    account_lower = account.lower().strip()
    for i in range(namespace.Stores.Count):
        store = namespace.Stores.Item(i + 1)
        if account_lower in store.DisplayName.lower():
            return store

    return None


def _require_store(namespace, account: str = ""):
    """Resolve store, raising ValueError if not found."""
    store = _resolve_store(namespace, account)
    if store is None:
        raise ValueError(f"Account '{account}' not found. Use list_accounts to see available accounts.")
    return store


# --- Helper: resolve folder by name ---

def _walk_folders(parent, name_lower: str):
    """Recursively search subfolders of parent for a folder matching name_lower."""
    for i in range(parent.Folders.Count):
        try:
            f = parent.Folders.Item(i + 1)
            if f.Name.lower() == name_lower:
                return f
            found = _walk_folders(f, name_lower)
            if found:
                return found
        except Exception:
            continue
    return None


def _resolve_folder(namespace, folder_name: str, store=None):
    """Resolve a folder name to an Outlook MAPIFolder object.

    Resolution order:
    1. Slash-delimited path (e.g. "Inbox/Receipts") — traverse segment by segment
    2. Built-in Outlook folder enum (inbox, sent, deleted, etc.)
    3. Root-level folder name match (fast path)
    4. Recursive depth-first search of entire folder tree (fallback)
    """
    folder_name = folder_name.strip()
    store = store or namespace.DefaultStore

    # Slash-delimited path: traverse segment by segment
    if "/" in folder_name:
        parts = [p.strip() for p in folder_name.split("/")]
        current = _resolve_folder(namespace, parts[0], store)
        if current is None:
            return None
        for part in parts[1:]:
            part_lower = part.lower()
            found = None
            for i in range(current.Folders.Count):
                try:
                    f = current.Folders.Item(i + 1)
                    if f.Name.lower() == part_lower:
                        found = f
                        break
                except Exception:
                    continue
            if found is None:
                return None
            current = found
        return current

    folder_lower = folder_name.lower()

    # Built-in Outlook folders
    if folder_lower in FOLDER_NAME_TO_ENUM:
        return store.GetDefaultFolder(FOLDER_NAME_TO_ENUM[folder_lower])

    # Root-level search (fast path)
    root = store.GetRootFolder()
    for i in range(root.Folders.Count):
        try:
            f = root.Folders.Item(i + 1)
            if f.Name.lower() == folder_lower:
                return f
        except Exception:
            continue

    # Recursive fallback: search entire folder tree
    return _walk_folders(root, folder_lower)


# --- Helper: resolve calendar by name ---

def _find_subfolder(parent, name: str):
    """Find a direct subfolder of parent by case-insensitive name."""
    name_lower = name.lower()
    for i in range(parent.Folders.Count):
        try:
            f = parent.Folders.Item(i + 1)
            if f.Name.lower() == name_lower:
                return f
        except Exception:
            continue
    return None


def _resolve_calendar(namespace, calendar_name: str = "", store=None):
    """Resolve a calendar name to an Outlook MAPIFolder holding appointments.

    An empty/blank name returns the store's default Calendar, so callers that
    don't care about secondary calendars keep their current behaviour.

    A name is resolved by trying, in order:
    1. A direct subfolder of the default Calendar (e.g. "Personal").
    2. The general folder resolver, which also accepts an explicit path
       ("Calendar/Personal") or a top-level calendar folder in the store.

    Raises ValueError if the name can't be resolved, or resolves to a folder
    that doesn't hold appointments, so pointing at "Inbox" fails clearly
    instead of returning nothing useful.
    """
    store = store or namespace.DefaultStore
    default_calendar = store.GetDefaultFolder(OL_FOLDER_CALENDAR)

    if not calendar_name or not calendar_name.strip():
        return default_calendar

    calendar_name = calendar_name.strip()

    target = _find_subfolder(default_calendar, calendar_name)
    if target is None:
        target = _resolve_folder(namespace, calendar_name, store)

    if target is None:
        raise ValueError(
            f"Calendar '{calendar_name}' not found. "
            "Use list_calendars to see the available calendar names."
        )

    try:
        item_type = target.DefaultItemType
    except Exception:
        item_type = None

    if item_type is not None and item_type != OL_APPOINTMENT_ITEM:
        raise ValueError(
            f"Folder '{calendar_name}' is not a calendar folder. "
            "Use list_calendars to see the available calendar names."
        )

    return target


# =====================================================================
# TOOL: list_accounts
# =====================================================================

@mcp.tool()
async def list_accounts() -> str:
    """List all Outlook accounts (stores) configured in the profile.

    Returns a JSON array of account objects with display_name, store_id,
    and is_default. Use the display_name (or a unique substring) as the
    'account' parameter in other tools to target a specific account.

    Returns:
        JSON array of account objects.
    """
    def _list(outlook, namespace):
        default_id = namespace.DefaultStore.StoreID
        results = []
        for i in range(namespace.Stores.Count):
            store = namespace.Stores.Item(i + 1)
            results.append({
                "display_name": store.DisplayName,
                "store_id": store.StoreID,
                "is_default": store.StoreID == default_id,
            })
        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list)
    except Exception as e:
        return f"Error listing accounts: {format_com_error(e)}"


# =====================================================================
# TOOL 1: send_email  (only registered when sending is enabled)
# =====================================================================

@_outbound_tool()
async def send_email(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    bcc: str = "",
    html_body: str = "",
    account: str = "",
) -> str:
    """Send an email using the user's Outlook account.

    Creates and sends an email immediately through the default Outlook profile.
    The email will appear in the user's Sent Items folder after sending.

    Args:
        to: One or more recipient email addresses, separated by semicolons.
            Example: "alice@example.com" or "alice@example.com; bob@example.com"
        subject: The email subject line.
        body: The plain-text body of the email. If html_body is also provided,
            both are set and Outlook will prefer the HTML version.
        cc: Optional. CC recipients, separated by semicolons.
        bcc: Optional. BCC recipients, separated by semicolons.
        html_body: Optional. HTML-formatted body. When provided, Outlook renders
            the email as HTML. The plain-text body serves as fallback.
        account: Optional. Account display name (or substring) to send from.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        A confirmation message with subject and recipients, or an error.
    """
    def _send(outlook, namespace, to, subject, body, cc, bcc, html_body, account):
        store = _require_store(namespace, account)
        mail = outlook.CreateItem(OL_MAIL_ITEM)
        # Set the sending account
        for acc in outlook.Session.Accounts:
            if acc.DeliveryStore.StoreID == store.StoreID:
                mail._oleobj_.Invoke(*(64209, 0, 8, 0, acc))  # SendUsingAccount
                break
        mail.To = to
        mail.Subject = subject
        mail.Body = body
        if cc:
            mail.CC = cc
        if bcc:
            mail.BCC = bcc
        if html_body:
            mail.HTMLBody = html_body
        mail.Send()
        return f"Email sent: '{subject}' to {to}"

    try:
        return await bridge.call(_send, to, subject, body, cc, bcc, html_body, account)
    except Exception as e:
        return f"Error sending email: {format_com_error(e)}"


# =====================================================================
# TOOL 1b: create_draft  (always available)
# =====================================================================

@mcp.tool()
async def create_draft(
    to: str,
    subject: str,
    body: str = "",
    cc: str = "",
    bcc: str = "",
    html_body: str = "",
    attachments: list[str] | str | None = None,
    signature: bool = True,
    account: str = "",
) -> str:
    """Compose a new email and save it to Drafts without sending it.

    The draft is built the way Outlook builds a new message: in the user's
    own "new mail" font and size, with their default signature for the
    account added below the text. So write only the message itself — no
    signature block, and no fonts/colours of your own unless asked for.

    The result includes the draft's entry_id. To change the draft later
    (text, recipients, subject, attachments) call update_draft with it —
    do not create another draft.

    Args:
        to: One or more recipient email addresses, separated by semicolons.
            Example: "alice@example.com" or "alice@example.com; bob@example.com"
        subject: The email subject line.
        body: The message text as plain text. Each line becomes a paragraph;
            leave an empty line between paragraphs. Ignored if html_body is
            given.
        cc: Optional. CC recipients, separated by semicolons.
        bcc: Optional. BCC recipients, separated by semicolons.
        html_body: Optional. The message as an HTML fragment, for bold,
            lists, links or tables (e.g. "<p>Hi Ana,</p><ul><li>one</li></ul>").
            Untagged <p>/<li> get the user's compose font; no <html>/<head>
            needed. Use instead of body, not in addition to it.
        attachments: Optional. File paths to attach, as a list (or one string
            separated by semicolons). Windows paths (C:\\Users\\...) or WSL
            paths (/mnt/c/..., /home/...) both work.
        signature: Add the user's default signature. Default true; set false
            only when the user asks for no signature.
        account: Optional. Account display name (or substring) to compose from.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON with entry_id, recipients, attachments and a preview of the text.
    """
    def _draft(outlook, namespace, to, subject, body, cc, bcc, html_body,
               attachments, signature, account):
        store = _require_store(namespace, account)
        mail = outlook.CreateItem(OL_MAIL_ITEM)
        # Account first: it decides which signature Outlook inserts.
        _set_sending_account(outlook, mail, store)
        mail.To = to
        mail.Subject = subject
        if cc:
            mail.CC = cc
        if bcc:
            mail.BCC = bcc
        insp = _compose_body(mail, body, html_body, signature)
        add_files(mail, attachments)
        mail.UnRead = True
        mail.Save()
        result = _draft_summary(mail, "draft_created")
        _close_inspector(insp)
        return result

    try:
        return await bridge.call(_draft, to, subject, body, cc, bcc, html_body,
                                 attachments, signature, account)
    except Exception as e:
        return f"Error creating draft: {format_com_error(e)}"


@mcp.tool()
async def update_draft(
    entry_id: str,
    to: str | None = None,
    cc: str | None = None,
    bcc: str | None = None,
    subject: str | None = None,
    body: str = "",
    html_body: str = "",
    body_mode: str = "replace",
    add_attachments: list[str] | str | None = None,
    remove_attachments: list[str] | str | None = None,
    account: str = "",
) -> str:
    """Edit an unsent draft in place (one from create_draft, reply_draft, or
    the Drafts folder). Only the fields you pass change.

    The message text is edited without touching the signature or, for a
    reply, the quoted thread below it, and new text uses the user's compose
    font. Find a draft's entry_id in the create_draft/reply_draft result or
    with list_emails(folder="drafts").

    Args:
        entry_id: EntryID of the draft.
        to: Optional. New To recipients (semicolon separated); replaces the
            current ones.
        cc: Optional. New CC recipients; "" clears CC.
        bcc: Optional. New BCC recipients; "" clears BCC.
        subject: Optional. New subject.
        body: Optional. New message text (plain text, a paragraph per line).
        html_body: Optional. New message text as an HTML fragment (use
            instead of body).
        body_mode: How body/html_body is applied: "replace" (default)
            replaces the text you wrote and keeps signature and quoted
            thread; "append" adds it after the current text; "replace_all"
            replaces the whole body including signature and thread.
        add_attachments: Optional. File paths to attach (list, or one string
            separated by semicolons; Windows or WSL paths).
        remove_attachments: Optional. Attachments to remove, by filename or
            by index from list_attachments (list or ';'-separated).
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON with the updated draft's fields, attachments and text preview.
    """
    def _update(outlook, namespace, entry_id, to, cc, bcc, subject, body,
                html_body, body_mode, add_attachments, remove_attachments,
                account):
        mode = (body_mode or "replace").lower().strip()
        if mode not in ("replace", "append", "replace_all"):
            return "Error: body_mode must be 'replace', 'append' or 'replace_all'."
        mail = _get_item(namespace, entry_id, account)
        if err := _check_item_class(mail, _OL_CLASS_MAIL, "mail item"):
            return err
        if mail.Sent:
            return ("Error: this email has been sent or received; only "
                    "unsent drafts can be edited. Use reply_draft to answer it.")
        changed = []
        if to is not None:
            mail.To = to
            changed.append("to")
        if cc is not None:
            mail.CC = cc
            changed.append("cc")
        if bcc is not None:
            mail.BCC = bcc
            changed.append("bcc")
        if subject is not None:
            mail.Subject = subject
            changed.append("subject")
        insp = None
        if body or html_body:
            if mail.BodyFormat == OL_FORMAT_HTML or html_body:
                # Have Outlook render the body as Word HTML (with the
                # compose styles defined) before editing it.
                insp = mail.GetInspector
                if mail.BodyFormat != OL_FORMAT_HTML:
                    mail.BodyFormat = OL_FORMAT_HTML
                frag = content_to_fragment(body, html_body)
                html = mail.HTMLBody
                if mode == "replace":
                    html = replace_user_content(html, frag)
                elif mode == "append":
                    html = append_user_content(html, frag)
                else:
                    html = remove_signature(html)
                    m = re.search(r"<body\b[^>]*>", html, re.I)
                    head = html[:m.end()] if m else ""
                    html = head + "<div class=WordSection1>" + frag + \
                        "</div></body></html>"
                mail.HTMLBody = html
            else:
                text = mail.Body or ""
                if mode == "append":
                    mail.Body = text.rstrip() + "\r\n\r\n" + body
                else:
                    mail.Body = body
            changed.append(f"body ({mode})")
        removed = _remove_attachment_specs(mail, remove_attachments)
        if removed:
            changed.append("attachments removed")
        added = add_files(mail, add_attachments)
        if added:
            changed.append("attachments added")
        if not changed:
            return "Nothing to update: pass at least one field to change."
        mail.Save()
        result = _draft_summary(
            mail, "draft_updated", changed=changed,
            removed_attachments=removed,
        )
        if insp is not None:
            _close_inspector(insp)
        return result

    try:
        return await bridge.call(
            _update, entry_id, to, cc, bcc, subject, body, html_body,
            body_mode, add_attachments, remove_attachments, account,
        )
    except Exception as e:
        return f"Error updating draft: {format_com_error(e)}"


# =====================================================================
# TOOL 2: list_emails
# =====================================================================

@mcp.tool()
async def list_emails(
    folder: str = "inbox",
    count: int = 10,
    unread_only: bool = False,
    start_date: str = "",
    end_date: str = "",
    account: str = "",
) -> str:
    """List recent emails from a specified Outlook folder.

    Returns a JSON array of email summaries sorted by received time (newest
    first). Each summary includes entry_id, subject, sender, sender_name,
    received_time, unread status, and attachment info.

    Use the entry_id from results to read full content with read_email,
    or to perform actions like mark_as_read, move_email, or reply_email.

    Args:
        folder: The folder to list. Case-insensitive names: "inbox" (default),
            "sent"/"sentmail", "drafts", "deleted"/"trash", "junk"/"spam",
            "outbox", "archive", or any custom folder name visible in
            list_folders output.
        count: Maximum number of emails to return. Default 10, max recommended 50.
        unread_only: If true, only return unread emails. Default false.
        start_date: Optional. Only return emails received on or after this date.
            ISO 8601 format (e.g. "2026-03-10" or "2026-03-10 09:00").
        end_date: Optional. Only return emails received on or before this date.
            ISO 8601 format. Default: now (if start_date is provided).
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON array of email summary objects.
    """
    def _list(outlook, namespace, folder, count, unread_only, start_date, end_date, account):
        count = min(max(1, count), 200)
        store = _require_store(namespace, account)
        target = _resolve_folder(namespace, folder, store)
        if not target:
            return json.dumps({"error": f"Folder '{folder}' not found"})

        items = target.Items
        items.Sort("[ReceivedTime]", True)

        # Build restriction filters
        restrictions = []
        if unread_only:
            restrictions.append("[UnRead] = True")
        if start_date:
            start = _parse_date(start_date)
            restrictions.append(f"[ReceivedTime] >= '{start.strftime('%m/%d/%Y %H:%M')}'")
        if end_date:
            end = _parse_date(end_date)
            restrictions.append(f"[ReceivedTime] <= '{end.strftime('%m/%d/%Y %H:%M')}'")
        elif start_date:
            # Default end to now when start is specified
            restrictions.append(f"[ReceivedTime] <= '{datetime.now().strftime('%m/%d/%Y %H:%M')}'")

        if restrictions:
            items = items.Restrict(" AND ".join(restrictions))

        results = []
        limit = min(count, items.Count)
        for i in range(limit):
            try:
                results.append(format_email_summary(items.Item(i + 1)))
            except Exception:
                continue
        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list, folder, count, unread_only, start_date, end_date, account)
    except Exception as e:
        return f"Error listing emails: {format_com_error(e)}"


# =====================================================================
# TOOL 3: read_email
# =====================================================================

@mcp.tool()
async def read_email(
    entry_id: str = "",
    subject_search: str = "",
    folder: str = "inbox",
    account: str = "",
) -> str:
    """Read the full content of a specific email.

    Retrieves complete email details including body text, recipients, CC,
    and metadata. Provide EITHER entry_id (preferred, exact match) OR
    subject_search (finds most recent match by subject substring).

    Args:
        entry_id: The unique Outlook EntryID of the email. Most reliable way
            to identify a specific email. Get this from list_emails or
            search_emails results.
        subject_search: Alternative to entry_id. A case-insensitive substring
            to search for in email subjects. Returns the most recent match.
        folder: Folder to search when using subject_search. Ignored when
            entry_id is provided. Default "inbox".
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Also reads meeting requests, cancellations and responses that arrive in
    the inbox: item_type says which ("email", "meeting_request",
    "meeting_cancellation", "meeting_accepted", ...), and meeting items carry
    a "meeting" block with start, end, location, organizer and your
    response.

    Returns:
        JSON object with full email details (entry_id, item_type, subject,
        sender, sender_name, received_time, unread, to, cc, body,
        attachments, and meeting info for meeting items).
    """
    def _read(outlook, namespace, entry_id, subject_search, folder, account):
        if entry_id:
            item = namespace.GetItemFromID(entry_id)
            return json.dumps(format_email_full(item), indent=2, default=str)

        if not subject_search:
            return json.dumps({"error": "Provide either entry_id or subject_search"})

        store = _require_store(namespace, account)
        target = _resolve_folder(namespace, folder, store)
        if not target:
            return json.dumps({"error": f"Folder '{folder}' not found"})

        safe_query = _safe_dasl(subject_search)
        filter_str = (
            f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{safe_query}%'"
        )
        items = target.Items.Restrict(filter_str)
        items.Sort("[ReceivedTime]", True)
        if items.Count == 0:
            return json.dumps({"error": f"No email found matching '{subject_search}'"})

        return json.dumps(format_email_full(items.Item(1)), indent=2, default=str)

    try:
        return await bridge.call(_read, entry_id, subject_search, folder, account)
    except Exception as e:
        return f"Error reading email: {format_com_error(e)}"


# =====================================================================
# TOOL 4: mark_as_read
# =====================================================================

@mcp.tool()
async def mark_as_read(entry_id: str, account: str = "") -> str:
    """Mark a specific email as read in Outlook.

    Changes the unread status to read, same as clicking on an email in Outlook.
    The change is persisted immediately and synced to the server.

    Args:
        entry_id: The unique Outlook EntryID of the email. Get this from
            list_emails or search_emails results.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation message with the email subject, or an error.
    """
    def _mark(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _MESSAGE_CLASSES, "message"):
            return err
        subject = item.Subject
        item.UnRead = False
        item.Save()
        return f"Marked as read: '{subject}'"

    try:
        return await bridge.call(_mark, entry_id, account)
    except Exception as e:
        return f"Error marking email as read: {format_com_error(e)}"


# =====================================================================
# TOOL 5: mark_as_unread
# =====================================================================

@mcp.tool()
async def mark_as_unread(entry_id: str, account: str = "") -> str:
    """Mark a specific email as unread in Outlook.

    Restores a previously read email to unread status. Useful for flagging
    emails that need follow-up attention. Persisted immediately.

    Args:
        entry_id: The unique Outlook EntryID of the email. Get this from
            list_emails or search_emails results.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation message with the email subject, or an error.
    """
    def _mark(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _MESSAGE_CLASSES, "message"):
            return err
        subject = item.Subject
        item.UnRead = True
        item.Save()
        return f"Marked as unread: '{subject}'"

    try:
        return await bridge.call(_mark, entry_id, account)
    except Exception as e:
        return f"Error marking email as unread: {format_com_error(e)}"


# =====================================================================
# TOOL 6: move_email
# =====================================================================

@mcp.tool()
async def move_email(
    entry_id: str,
    target_folder: str = "archive",
    account: str = "",
) -> str:
    """Move an email to a different Outlook folder.

    Moves the specified email from its current location to the target folder.
    IMPORTANT: After moving, the email gets a NEW entry_id — the old one
    becomes invalid. Common use: archiving emails after processing.

    Args:
        entry_id: The unique Outlook EntryID of the email to move.
        target_folder: Destination folder name. Default is "archive". Supports
            same names as list_emails: "archive", "inbox", "sent", "deleted"/
            "trash", "drafts", "junk"/"spam", or any custom folder name.
        account: Optional. Account display name (or substring) to resolve
            the target folder in. Default: primary account.

    Returns:
        Confirmation with email subject and destination, or an error.
    """
    def _move(outlook, namespace, entry_id, target_folder, account):
        item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _MESSAGE_CLASSES, "message"):
            return err
        subject = item.Subject

        store = _require_store(namespace, account)
        dest = _resolve_folder(namespace, target_folder, store)
        if not dest:
            return f"Error: Target folder '{target_folder}' not found. Use list_folders to see available folders."

        item.Move(dest)
        return f"Moved '{subject}' to {target_folder}"

    try:
        return await bridge.call(_move, entry_id, target_folder, account)
    except Exception as e:
        return f"Error moving email: {format_com_error(e)}"


# =====================================================================
# TOOL 7: reply_email  (only registered when sending is enabled)
# =====================================================================

@_outbound_tool()
async def reply_email(
    entry_id: str,
    body: str,
    reply_all: bool = False,
    account: str = "",
) -> str:
    """Reply to an email in Outlook.

    Creates and sends a reply, preserving the original message thread.
    Use reply_all=True to reply to all recipients (sender + CC list).

    Args:
        entry_id: The unique Outlook EntryID of the email to reply to.
        body: The reply message text. Prepended above the original message
            in the email thread.
        reply_all: If true, reply to all recipients (sender + all CC/To).
            If false (default), reply only to the sender.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation indicating the reply was sent, or an error.
    """
    def _reply(outlook, namespace, entry_id, body, reply_all, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _REPLYABLE_CLASSES, "email or meeting message"):
            return err
        subject = item.Subject
        reply_item = item.ReplyAll() if reply_all else item.Reply()
        _compose_body(reply_item, body, "", signature=True)
        reply_item.Send()
        return f"Reply sent to '{subject}' (reply_all={reply_all})"

    try:
        return await bridge.call(_reply, entry_id, body, reply_all, account)
    except Exception as e:
        return f"Error replying to email: {format_com_error(e)}"


# =====================================================================
# TOOL 7b: reply_draft  (always available)
# =====================================================================

@mcp.tool()
async def reply_draft(
    entry_id: str,
    body: str = "",
    reply_all: bool = False,
    html_body: str = "",
    attachments: list[str] | str | None = None,
    account: str = "",
) -> str:
    """Compose a reply to an email and save it to Drafts without sending it.

    Built the way Outlook builds a reply: the text goes above the quoted
    thread (whose formatting is kept), in the user's reply font, with their
    reply signature if they have one configured. Write only the message
    itself. The result has the draft's entry_id — use update_draft with it
    for later changes.

    Args:
        entry_id: The unique Outlook EntryID of the email to reply to.
        body: The reply text as plain text, a paragraph per line. Ignored if
            html_body is given.
        reply_all: If true, address the reply to all recipients (sender +
            all CC/To). If false (default), address only the sender.
        html_body: Optional. The reply as an HTML fragment (use instead of
            body).
        attachments: Optional. File paths to attach (list, or one string
            separated by semicolons; Windows or WSL paths). Attachments of
            the original email are not carried over to a reply.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON with the reply draft's entry_id, recipients and a text preview.
    """
    def _reply_draft(outlook, namespace, entry_id, body, reply_all, html_body,
                     attachments, account):
        item = _get_item(namespace, entry_id, account)
        if err := _check_item_class(item, _REPLYABLE_CLASSES, "email or meeting message"):
            return err
        reply_item = item.ReplyAll() if reply_all else item.Reply()
        insp = _compose_body(reply_item, body, html_body, signature=True)
        add_files(reply_item, attachments)
        reply_item.UnRead = True
        reply_item.Save()
        result = _draft_summary(reply_item, "reply_draft_created",
                                reply_all=reply_all)
        _close_inspector(insp)
        return result

    try:
        return await bridge.call(_reply_draft, entry_id, body, reply_all,
                                 html_body, attachments, account)
    except Exception as e:
        return f"Error creating reply draft: {format_com_error(e)}"


# =====================================================================
# TOOL 8: list_folders
# =====================================================================

@mcp.tool()
async def list_folders(folder: str = "", max_depth: int = 3, account: str = "") -> str:
    """List mail folders in the user's Outlook mailbox.

    When called with no folder argument, lists top-level folders. Provide a
    folder name to drill into its subfolders — use this to browse the full
    folder tree step by step (e.g. first call with no folder to see top-level,
    then call with folder="Inbox" to see Inbox children, then
    folder="Inbox/Projects" to go deeper).

    Folder names from this output can be used directly in list_emails,
    move_email, search_emails, etc. Use slash-delimited paths for nested
    folders (e.g. "Inbox/Receipts/2026").

    Args:
        folder: Optional. Folder to list children of. Supports folder names
            ("Inbox"), slash paths ("Inbox/Receipts"), or built-in names
            ("sent", "drafts"). When empty, lists from the mailbox root.
        max_depth: How many levels deep to recurse below the starting folder.
            Default 3. Set to 1 to see only immediate children.
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON array of folder objects with name, full_path, item_count,
        unread_count, and subfolders (if any).
    """
    def _list(outlook, namespace, folder, max_depth, account):
        max_depth = min(max(1, max_depth), 10)
        store = _require_store(namespace, account)

        if folder:
            start = _resolve_folder(namespace, folder, store)
            if not start:
                return json.dumps({"error": f"Folder '{folder}' not found"})
            base_path = folder
        else:
            start = store.GetRootFolder()
            base_path = ""

        def walk(f, depth, path_prefix):
            current_path = f"{path_prefix}/{f.Name}" if path_prefix else f.Name
            result = {
                "name": f.Name,
                "full_path": current_path,
                "item_count": f.Items.Count,
                "unread_count": f.UnReadItemCount,
            }
            if depth < max_depth:
                children = []
                for i in range(f.Folders.Count):
                    try:
                        child = f.Folders.Item(i + 1)
                        children.append(walk(child, depth + 1, current_path))
                    except Exception:
                        continue
                if children:
                    result["subfolders"] = children
            return result

        folders = []
        for i in range(start.Folders.Count):
            try:
                child = start.Folders.Item(i + 1)
                folders.append(walk(child, 1, base_path))
            except Exception:
                continue
        return json.dumps(folders, indent=2, default=str)

    try:
        return await bridge.call(_list, folder, max_depth, account)
    except Exception as e:
        return f"Error listing folders: {format_com_error(e)}"


# =====================================================================
# TOOL 9: search_emails
# =====================================================================

@mcp.tool()
async def search_emails(
    query: str,
    folder: str = "inbox",
    count: int = 10,
    start_date: str = "",
    end_date: str = "",
    account: str = "",
) -> str:
    """Search for emails in Outlook using text search.

    Searches email subjects and bodies using Outlook's DASL filter.
    Results are sorted by received time (newest first). Each result
    includes entry_id for further operations.

    Args:
        query: The search term (case-insensitive substring match).
            Examples: "budget report", "meeting notes", "quarterly".
        folder: Folder to search in. Default "inbox". Supports same
            names as list_emails.
        count: Maximum results to return. Default 10.
        start_date: Optional. Only return emails received on or after this date.
            ISO 8601 format (e.g. "2026-03-10" or "2026-03-10 09:00").
        end_date: Optional. Only return emails received on or before this date.
            ISO 8601 format. Default: now (if start_date is provided).
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON array of matching email summaries, or an error.
    """
    def _search(outlook, namespace, query, folder, count, start_date, end_date, account):
        count = min(max(1, count), 200)
        store = _require_store(namespace, account)
        target = _resolve_folder(namespace, folder, store)
        if not target:
            return json.dumps({"error": f"Folder '{folder}' not found"})

        safe_query = _safe_dasl(query)
        dasl_parts = [
            f"(\"urn:schemas:httpmail:subject\" LIKE '%{safe_query}%' OR "
            f"\"urn:schemas:httpmail:textdescription\" LIKE '%{safe_query}%')"
        ]
        if start_date:
            start = _parse_date(start_date)
            dasl_parts.append(
                f"\"urn:schemas:httpmail:datereceived\" >= '{start.strftime('%m/%d/%Y %H:%M')}'"
            )
        if end_date:
            end = _parse_date(end_date)
            dasl_parts.append(
                f"\"urn:schemas:httpmail:datereceived\" <= '{end.strftime('%m/%d/%Y %H:%M')}'"
            )
        elif start_date:
            dasl_parts.append(
                f"\"urn:schemas:httpmail:datereceived\" <= '{datetime.now().strftime('%m/%d/%Y %H:%M')}'"
            )

        filter_str = "@SQL=" + " AND ".join(dasl_parts)
        items = target.Items.Restrict(filter_str)
        items.Sort("[ReceivedTime]", True)

        results = []
        limit = min(count, items.Count)
        for i in range(limit):
            try:
                results.append(format_email_summary(items.Item(i + 1)))
            except Exception:
                continue
        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_search, query, folder, count, start_date, end_date, account)
    except Exception as e:
        return f"Error searching emails: {format_com_error(e)}"


# =====================================================================
# CALENDAR TOOLS
# =====================================================================


# --- Helper: parse ISO date string ---

def _parse_date(date_str: str) -> datetime:
    """Parse ISO 8601 date string like '2026-02-25 14:00' or '2026-02-25T14:00:00'."""
    return datetime.fromisoformat(date_str)


# =====================================================================
# TOOL: list_calendars
# =====================================================================

@mcp.tool()
async def list_calendars(account: str = "") -> str:
    """List the calendars available in Outlook.

    Returns the default calendar plus any secondary calendars configured
    under it (e.g. "Personal", a shared or subscribed calendar). Each entry
    has name, path, item_count, and is_default.

    Pass a name (or path) from these results as the `calendar` argument to
    list_events or search_events to read that calendar instead of the
    default one.

    Args:
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON array of calendar objects.
    """
    def _list(outlook, namespace, account):
        store = _require_store(namespace, account)
        default_calendar = store.GetDefaultFolder(OL_FOLDER_CALENDAR)

        try:
            default_count = default_calendar.Items.Count
        except Exception:
            default_count = None

        results = [{
            "name": default_calendar.Name,
            "path": default_calendar.Name,
            "item_count": default_count,
            "is_default": True,
        }]

        def walk(folder, prefix):
            for i in range(folder.Folders.Count):
                try:
                    child = folder.Folders.Item(i + 1)
                except Exception:
                    continue
                try:
                    if child.DefaultItemType != OL_APPOINTMENT_ITEM:
                        continue
                except Exception:
                    continue
                path = f"{prefix}/{child.Name}"
                try:
                    item_count = child.Items.Count
                except Exception:
                    item_count = None
                results.append({
                    "name": child.Name,
                    "path": path,
                    "item_count": item_count,
                    "is_default": False,
                })
                walk(child, path)

        walk(default_calendar, default_calendar.Name)

        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list, account)
    except Exception as e:
        return f"Error listing calendars: {format_com_error(e)}"


# =====================================================================
# TOOL 10: list_events
# =====================================================================

@mcp.tool()
async def list_events(
    start_date: str = "",
    end_date: str = "",
    count: int = 20,
    account: str = "",
    calendar: str = "",
    category: str = "",
) -> str:
    """List upcoming calendar events from Outlook.

    Returns a JSON array of event summaries within a date range, sorted by
    start time. Includes recurring event occurrences. Each summary has
    entry_id, subject, start, end, duration, location, organizer, attendees,
    and status info.

    Use entry_id from results with get_event, update_event, delete_event,
    or respond_to_meeting.

    Args:
        start_date: Start of date range in ISO 8601 format (e.g. "2026-02-25"
            or "2026-02-25 09:00"). Default: now.
        end_date: End of date range. Default: 7 days from start_date.
        count: Maximum number of events to return. Default 20.
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.
        calendar: Optional. Name of a secondary calendar to read instead of
            the default one (e.g. "Personal"), or an explicit path
            ("Calendar/Personal"). Default: the account's main calendar.
            Use list_calendars to see the available names.
        category: Optional. Only events with this colour category (e.g.
            "Teaching"); several may be given separated by commas (any
            matches). count then applies to the matching events.

    Returns:
        JSON array of event summary objects.
    """
    def _list(outlook, namespace, start_date, end_date, count, account, calendar,
              category):
        count = min(max(1, count), 200)
        store = _require_store(namespace, account)
        target = _resolve_calendar(namespace, calendar, store)
        items = target.Items

        # CRITICAL ORDER: Sort BEFORE IncludeRecurrences BEFORE Restrict
        items.Sort("[Start]")
        items.IncludeRecurrences = True

        start = _parse_date(start_date) if start_date else datetime.now()
        end = _parse_date(end_date) if end_date else start + timedelta(days=7)

        restrict = (
            f"[Start] >= '{start.strftime('%m/%d/%Y %H:%M')}' "
            f"AND [Start] <= '{end.strftime('%m/%d/%Y %H:%M')}'"
        )
        filtered = items.Restrict(restrict)

        results = []
        for item in filtered:
            try:
                if not _has_category(item, category):
                    continue
                results.append(format_event_summary(item))
            except Exception:
                continue
            if len(results) >= count:
                break

        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list, start_date, end_date, count, account,
                                 calendar, category)
    except Exception as e:
        return f"Error listing events: {format_com_error(e)}"


# =====================================================================
# TOOL 11: get_event
# =====================================================================

@mcp.tool()
async def get_event(entry_id: str, account: str = "") -> str:
    """Read the full details of a specific calendar event.

    Retrieves complete event information including body/description,
    attendees, recurrence status, reminders, and response status.

    Args:
        entry_id: The unique Outlook EntryID of the event. Get this from
            list_events or search_events results.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON object with full event details.
    """
    def _get(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        return json.dumps(format_event_full(item), indent=2, default=str)

    try:
        return await bridge.call(_get, entry_id, account)
    except Exception as e:
        return f"Error reading event: {format_com_error(e)}"


# =====================================================================
# TOOL 12: create_event
# =====================================================================

@mcp.tool()
async def create_event(
    subject: str,
    start: str,
    end: str,
    location: str = "",
    body: str = "",
    all_day: bool = False,
    reminder_minutes: int = 15,
    attachments: list[str] | str | None = None,
    private: bool = False,
    categories: list[str] | str | None = None,
    account: str = "",
) -> str:
    """Create a personal calendar appointment (no attendees).

    Creates and saves an appointment on the user's calendar. This is a
    personal event — no meeting invitations are sent. Use create_meeting
    instead if you need to invite attendees.

    Args:
        subject: The event title.
        start: Start time in ISO 8601 format. Examples: "2026-02-25 14:00",
            "2026-02-25T14:00:00". For all-day events, use just the date:
            "2026-02-25".
        end: End time in ISO 8601 format. For all-day events, use the next
            day: "2026-02-26".
        location: Optional. Event location (e.g. "Conference Room A",
            "Microsoft Teams Meeting").
        body: Optional. Description or notes for the event.
        all_day: If true, creates an all-day event. Default false.
        reminder_minutes: Minutes before the event to show a reminder.
            Default 15. Set to 0 to disable reminder.
        attachments: Optional. File paths to attach (list, or one string
            separated by semicolons; Windows paths or WSL paths such as
            /mnt/c/... or /home/...).
        private: Mark the event private: people you share your calendar
            with see only that you are busy, not the subject or details.
        categories: Optional. Outlook colour categories for the event, e.g.
            "Teaching" or ["Lab", "Masters thesis"]. Must be existing
            category names (list_categories); matched case-insensitively.
        account: Optional. Account display name (or substring) to create
            the event in. Default: primary account.

    Returns:
        Confirmation with event subject and entry_id, or an error.
    """
    def _create(outlook, namespace, subject, start, end, location, body,
                all_day, reminder_minutes, attachments, private, categories,
                account):
        if categories is not None:
            _resolve_categories(namespace, categories)  # validate first
        appt = outlook.CreateItem(OL_APPOINTMENT_ITEM)
        # Move to correct store's calendar if account specified
        if account:
            store = _require_store(namespace, account)
            cal = store.GetDefaultFolder(OL_FOLDER_CALENDAR)
            appt.Move(cal)
            appt = namespace.GetItemFromID(appt.EntryID)
        appt.Subject = subject
        appt.Start = start
        appt.End = end
        if location:
            appt.Location = location
        if body:
            appt.Body = body
        appt.AllDayEvent = all_day
        if reminder_minutes > 0:
            appt.ReminderSet = True
            appt.ReminderMinutesBeforeStart = reminder_minutes
        else:
            appt.ReminderSet = False
        _apply_private_and_categories(namespace, appt, private or None, categories)
        add_files(appt, attachments)
        appt.Save()
        return json.dumps({
            "status": "created",
            "subject": appt.Subject,
            "start": local_datetime_str(appt.Start),
            "end": local_datetime_str(appt.End),
            "entry_id": appt.EntryID,
            "private": appt.Sensitivity == OL_SENSITIVITY_PRIVATE,
            "categories": appt.Categories or "",
            "attachments": list_attachment_infos(appt),
        }, indent=2, default=str)

    try:
        return await bridge.call(
            _create, subject, start, end, location, body, all_day,
            reminder_minutes, attachments, private, categories, account,
        )
    except Exception as e:
        return f"Error creating event: {format_com_error(e)}"


# =====================================================================
# TOOL 13: create_meeting
# =====================================================================

@mcp.tool()
async def create_meeting(
    subject: str,
    start: str,
    end: str,
    required_attendees: str,
    location: str = "",
    body: str = "",
    optional_attendees: str = "",
    attachments: list[str] | str | None = None,
    private: bool = False,
    categories: list[str] | str | None = None,
    reminder_minutes: int = 15,
    account: str = "",
) -> str:
    """Create a meeting with attendees on the user's calendar.

    When outbound sending is disabled on this server (the default), the
    meeting is saved on the calendar with its attendees but NO invitations
    are sent: tell the user to open it in Outlook and press Send. Only when
    sending is enabled (OUTLOOK_MCP_ALLOW_SEND=1) do invitations go out
    immediately. To invite people to an existing event, use update_event
    with add_required_attendees instead of creating a second event.

    Args:
        subject: The meeting title.
        start: Start time in ISO 8601 format (e.g. "2026-02-25 14:00").
        end: End time in ISO 8601 format (e.g. "2026-02-25 15:00").
        required_attendees: Required attendee email addresses, separated by
            semicolons. Example: "alice@example.com; bob@example.com"
        location: Optional. Meeting location (e.g. "Teams", "Room 301").
        body: Optional. Meeting description or agenda.
        optional_attendees: Optional. Optional attendee emails, separated
            by semicolons.
        attachments: Optional. File paths to attach (list, or one string
            separated by semicolons; Windows paths or WSL paths such as
            /mnt/c/... or /home/...).
        private: Mark the meeting private: people you share your calendar
            with see only that you are busy, not the subject or details.
        categories: Optional. Outlook colour categories for the meeting, e.g.
            "Teaching" or ["Lab", "Masters thesis"]. Must be existing
            category names (list_categories); matched case-insensitively.
        reminder_minutes: Minutes before the start to remind you. Default
            15; 0 turns the reminder off.
        account: Optional. Account display name (or substring) to send from.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        Confirmation with the entry_id, saying whether invitations were sent.
    """
    def _create(outlook, namespace, subject, start, end, required_attendees,
                location, body, optional_attendees, attachments, private,
                categories, reminder_minutes, account):
        if categories is not None:
            _resolve_categories(namespace, categories)  # validate first
        appt = outlook.CreateItem(OL_APPOINTMENT_ITEM)
        # Set sending account
        if account:
            store = _require_store(namespace, account)
            for acc in outlook.Session.Accounts:
                if acc.DeliveryStore.StoreID == store.StoreID:
                    appt._oleobj_.Invoke(*(64209, 0, 8, 0, acc))
                    break
        appt.Subject = subject
        appt.Start = start
        appt.End = end
        appt.MeetingStatus = OL_MEETING
        if location:
            appt.Location = location
        if body:
            appt.Body = body

        for addr in required_attendees.split(";"):
            addr = addr.strip()
            if addr:
                recip = appt.Recipients.Add(addr)
                recip.Type = OL_REQUIRED

        if optional_attendees:
            for addr in optional_attendees.split(";"):
                addr = addr.strip()
                if addr:
                    recip = appt.Recipients.Add(addr)
                    recip.Type = OL_OPTIONAL

        appt.Recipients.ResolveAll()
        _apply_private_and_categories(namespace, appt, private or None, categories)
        if reminder_minutes > 0:
            appt.ReminderSet = True
            appt.ReminderMinutesBeforeStart = reminder_minutes
        else:
            appt.ReminderSet = False
        added = add_files(appt, attachments)
        att_note = (
            f" Attached: {', '.join(a['filename'] for a in added)}." if added else ""
        )

        if not sending_allowed():
            # Save the meeting with its attendees but don't invite anyone.
            # It sits on the calendar with an unsent invitation, which the
            # user sends from Outlook.
            appt.Save()
            return (
                f"Meeting '{subject}' saved to the calendar with attendees "
                f"{required_attendees}, but NO invitations were sent — "
                f"outbound sending is disabled on this server. Open it in "
                f"Outlook and press Send to invite them, or set "
                f"{ALLOW_SEND_ENV}=1 in the MCP server's environment."
                f"{att_note} entry_id: {appt.EntryID}"
            )

        appt.Send()
        return (
            f"Meeting '{subject}' created and invitations sent to "
            f"{required_attendees}.{att_note}"
        )

    try:
        return await bridge.call(
            _create, subject, start, end, required_attendees, location, body,
            optional_attendees, attachments, private, categories,
            reminder_minutes, account,
        )
    except Exception as e:
        return f"Error creating meeting: {format_com_error(e)}"


# =====================================================================
# TOOL 14: update_event
# =====================================================================

@mcp.tool()
async def update_event(
    entry_id: str,
    subject: str = "",
    start: str = "",
    end: str = "",
    location: str = "",
    body: str = "",
    add_attachments: list[str] | str | None = None,
    remove_attachments: list[str] | str | None = None,
    private: bool | None = None,
    categories: list[str] | str | None = None,
    add_required_attendees: str = "",
    add_optional_attendees: str = "",
    remove_attendees: str = "",
    account: str = "",
) -> str:
    """Update an existing calendar event: time, text, attachments, private
    flag, categories and attendees. Only the fields you provide change.

    Adding attendees to a personal appointment turns it into a meeting.
    Nothing is ever sent by this tool: changes are saved on your calendar,
    and attendees learn of a new invitation or an update only when the user
    opens the event in Outlook and presses Send / Send Update.

    Args:
        entry_id: The unique Outlook EntryID of the event to update.
        subject: Optional. New event title.
        start: Optional. New start time in ISO 8601 format.
        end: Optional. New end time in ISO 8601 format.
        location: Optional. New location.
        body: Optional. New description/notes.
        add_attachments: Optional. File paths to attach (list, or one string
            separated by semicolons; Windows or WSL paths).
        remove_attachments: Optional. Attachments to remove, by filename or
            by index from list_attachments.
        private: Optional. true marks the event private (others sharing
            your calendar see only "busy"); false makes it normal again.
            Omit to leave unchanged.
        categories: Optional. Colour categories to set, replacing the
            current ones, e.g. "Teaching" or ["Lab", "Teaching"]; "" clears
            them. Existing category names only (list_categories). Omit to
            leave unchanged. For a recurring event this changes the series.
        add_required_attendees: Optional. Email addresses to invite as
            required attendees, separated by semicolons.
        add_optional_attendees: Optional. Email addresses to invite as
            optional attendees, separated by semicolons.
        remove_attendees: Optional. Attendees to remove, by email address
            or display name, separated by semicolons.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Attendees can only be changed on events you organize, not on meetings
    you were invited to.

    Returns:
        Confirmation with updated event details, or an error.
    """
    def _update(outlook, namespace, entry_id, subject, start, end, location, body,
                add_attachments, remove_attachments, private, categories,
                add_required_attendees, add_optional_attendees,
                remove_attendees, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _OL_CLASS_APPOINTMENT, "appointment/meeting item"):
            return err
        if subject:
            item.Subject = subject
        if start:
            item.Start = start
        if end:
            item.End = end
        if location:
            item.Location = location
        if body:
            item.Body = body
        _apply_private_and_categories(namespace, item, private, categories)
        attendee_change = bool(add_required_attendees or add_optional_attendees
                               or remove_attendees)
        if attendee_change and item.MeetingStatus in (
                OL_MEETING_RECEIVED, OL_MEETING_RECEIVED_AND_CANCELED):
            return ("Error: this is a meeting you were invited to; only the "
                    "organizer can change its attendees.")
        removed_people = []
        for spec in _split_addresses(remove_attendees):
            for i in range(item.Recipients.Count, 0, -1):
                if _recipient_matches(item.Recipients.Item(i), spec):
                    removed_people.append(item.Recipients.Item(i).Name)
                    item.Recipients.Remove(i)
                    break
            else:
                current = [item.Recipients.Item(i).Name
                           for i in range(1, item.Recipients.Count + 1)]
                raise LookupError(
                    f"No attendee matching '{spec}' "
                    f"(attendees: {', '.join(current) or 'none'})")
        added_people = []
        for value, kind in ((add_required_attendees, OL_REQUIRED),
                            (add_optional_attendees, OL_OPTIONAL)):
            for addr in _split_addresses(value):
                recip = item.Recipients.Add(addr)
                recip.Type = kind
                added_people.append(addr)
        if added_people:
            item.Recipients.ResolveAll()
            if item.MeetingStatus == OL_NON_MEETING:
                item.MeetingStatus = OL_MEETING
        removed = _remove_attachment_specs(item, remove_attachments)
        add_files(item, add_attachments)
        item.Save()
        return json.dumps({
            "status": "updated",
            "subject": item.Subject,
            "start": local_datetime_str(item.Start),
            "end": local_datetime_str(item.End),
            "location": item.Location or "",
            "entry_id": item.EntryID,
            "private": item.Sensitivity == OL_SENSITIVITY_PRIVATE,
            "categories": item.Categories or "",
            "required_attendees": item.RequiredAttendees or "",
            "optional_attendees": item.OptionalAttendees or "",
            "attendees_added": added_people,
            "attendees_removed": removed_people,
            "removed_attachments": removed,
            "attachments": list_attachment_infos(item),
            "note": (
                "Saved on your calendar only; nothing was sent. Attendees "
                "get the invitation/update when you open the event in "
                "Outlook and press Send."
            ) if item.MeetingStatus == OL_MEETING else "",
        }, indent=2, default=str)

    try:
        return await bridge.call(
            _update, entry_id, subject, start, end, location, body,
            add_attachments, remove_attachments, private, categories,
            add_required_attendees, add_optional_attendees, remove_attendees,
            account,
        )
    except Exception as e:
        return f"Error updating event: {format_com_error(e)}"


# =====================================================================
# TOOL 15: delete_event
# =====================================================================

@mcp.tool()
async def delete_event(entry_id: str, account: str = "") -> str:
    """Delete a calendar event, or cancel a meeting you organize.

    - Personal appointment: deleted.
    - Meeting you organize whose invitation was never sent: deleted; nobody
      is notified because nobody was invited yet.
    - Meeting you organize whose invitation was sent: when outbound sending
      is enabled, it is cancelled and attendees get a cancellation notice.
      When sending is disabled (the default) this is refused — the user
      must cancel it in Outlook so attendees are told.
    - Meeting you were invited to: removed from your calendar only; no
      response is sent to the organizer (use Outlook to decline).

    Args:
        entry_id: The unique Outlook EntryID of the event to delete/cancel.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation with the event subject, or an error.
    """
    def _delete(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _OL_CLASS_APPOINTMENT, "appointment/meeting item"):
            return err
        subject = item.Subject
        meeting_status = item.MeetingStatus

        # If this is a meeting we organized and invited people to, cancel it
        # (sends notices). An invitation that never went out notified nobody,
        # so that meeting can simply be deleted.
        if meeting_status == OL_MEETING and _invitations_sent(item):
            if not sending_allowed():
                # Deleting it anyway would drop the meeting off this calendar
                # while every attendee kept it — worse than doing nothing.
                return sending_disabled_message(
                    f"cancelling the meeting '{subject}'"
                )
            item.MeetingStatus = OL_MEETING_CANCELED
            item.Send()
            return f"Meeting canceled: '{subject}' (cancellation sent to attendees)"

        # Otherwise just delete
        item.Delete()
        if meeting_status == OL_MEETING:
            return (f"Event deleted: '{subject}' (its invitation had never "
                    "been sent, so nobody was notified)")
        return f"Event deleted: '{subject}'"

    try:
        return await bridge.call(_delete, entry_id, account)
    except Exception as e:
        return f"Error deleting event: {format_com_error(e)}"


# =====================================================================
# TOOL 16: respond_to_meeting
# =====================================================================

@mcp.tool()
async def respond_to_meeting(
    entry_id: str,
    response: str,
    account: str = "",
) -> str:
    """Respond to a meeting invitation (accept, decline, or tentative).

    A response is sent to the organizer, so when outbound sending is
    disabled on this server (the default) this is refused and the user
    must respond in Outlook. When sending is enabled, the response is sent
    and your calendar updated accordingly.

    Args:
        entry_id: The unique Outlook EntryID of the meeting to respond to.
            Get this from list_events or search_events.
        response: Your response. Must be one of: "accept", "decline",
            or "tentative".
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation of your response, or an error.
    """
    def _respond(outlook, namespace, entry_id, response, account):
        response_map = {
            "accept": OL_RESPONSE_ACCEPTED,
            "decline": OL_RESPONSE_DECLINED,
            "tentative": OL_RESPONSE_TENTATIVE,
        }
        response_lower = response.lower().strip()
        if response_lower not in response_map:
            return f"Error: response must be 'accept', 'decline', or 'tentative'. Got: '{response}'"

        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _OL_CLASS_APPOINTMENT, "appointment/meeting item"):
            return err
        subject = item.Subject

        if not sending_allowed():
            # The organizer is told what you chose, so this is outbound.
            return sending_disabled_message(
                f"responding '{response_lower}' to the meeting '{subject}'"
            )

        response_item = item.Respond(response_map[response_lower])
        response_item.Send()
        return f"Responded '{response_lower}' to meeting: '{subject}'"

    try:
        return await bridge.call(_respond, entry_id, response, account)
    except Exception as e:
        return f"Error responding to meeting: {format_com_error(e)}"


# =====================================================================
# TOOL 17: search_events
# =====================================================================

@mcp.tool()
async def search_events(
    query: str,
    start_date: str = "",
    end_date: str = "",
    count: int = 10,
    account: str = "",
    calendar: str = "",
    category: str = "",
) -> str:
    """Search for calendar events by keyword and/or colour category.

    Searches event subjects within a date range. Results are sorted by
    start time. Includes recurring event occurrences.

    Args:
        query: The search term (case-insensitive substring match on subject).
            Examples: "standup", "review", "1:1". "" matches every event
            (useful with category).
        start_date: Start of search range in ISO 8601 format. Default: 30
            days ago.
        end_date: End of search range. Default: 30 days from now.
        count: Maximum results to return. Default 10.
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.
        calendar: Optional. Name of a secondary calendar to search instead of
            the default one (e.g. "Personal"), or an explicit path
            ("Calendar/Personal"). Default: the account's main calendar.
        category: Optional. Only events with this colour category (e.g.
            "Lab"); several separated by commas (any matches).
            Use list_calendars to see the available names.

    Returns:
        JSON array of matching event summaries.
    """
    def _search(outlook, namespace, query, start_date, end_date, count, account,
                calendar, category):
        count = min(max(1, count), 200)
        store = _require_store(namespace, account)
        target = _resolve_calendar(namespace, calendar, store)
        items = target.Items
        items.Sort("[Start]")
        items.IncludeRecurrences = True

        start = _parse_date(start_date) if start_date else datetime.now() - timedelta(days=30)
        end = _parse_date(end_date) if end_date else datetime.now() + timedelta(days=30)

        restrict = (
            f"[Start] >= '{start.strftime('%m/%d/%Y %H:%M')}' "
            f"AND [Start] <= '{end.strftime('%m/%d/%Y %H:%M')}'"
        )
        filtered = items.Restrict(restrict)

        query_lower = query.lower()
        results = []
        for item in filtered:
            if query_lower in (item.Subject or "").lower():
                try:
                    if not _has_category(item, category):
                        continue
                    results.append(format_event_summary(item))
                except Exception:
                    continue
                if len(results) >= count:
                    break

        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(
            _search, query, start_date, end_date, count, account, calendar,
            category,
        )
    except Exception as e:
        return f"Error searching events: {format_com_error(e)}"


# =====================================================================
# MEETING NOTIFICATION CHECK
# =====================================================================

_OL_FOLDER_SENT = 5
_OL_FOLDER_DELETED = 3


def _other_attendees(item, me: set[str]) -> list[str]:
    """Attendee display names/addresses, excluding the user themself.

    Matched on address only: a display name can be shared (e.g. the user's
    own private address saved under their name is a real attendee)."""
    out = []
    try:
        for i in range(1, item.Recipients.Count + 1):
            r = item.Recipients.Item(i)
            name, addr = (r.Name or ""), (r.Address or "")
            if addr.lower() in me:
                continue
            out.append(name or addr)
    except Exception:
        pass
    return out


def _series_end(item):
    """Last relevant time of an appointment (series end for recurring)."""
    try:
        if item.IsRecurring:
            pat = item.GetRecurrencePattern()
            if pat.NoEndDate:
                return datetime(9999, 1, 1)
            return pat.PatternEndDate.replace(tzinfo=None)
    except Exception:
        pass
    return item.End.replace(tzinfo=None)


_PID_LID_CLEAN_GLOBAL_OBJECT_ID = (
    "http://schemas.microsoft.com/mapi/id/"
    "{6ED8DA90-450B-101B-98DA-00AA003F1305}/00230102"
)


def _clean_global_id(item) -> str | None:
    """Meeting identity shared by the calendar item and every request /
    update / cancellation message for it (MeetingItems have no
    GlobalAppointmentID, so that property cannot be used for matching)."""
    try:
        pa = item.PropertyAccessor
        return pa.BinaryToString(pa.GetProperty(_PID_LID_CLEAN_GLOBAL_OBJECT_ID))
    except Exception:
        return None


def _meeting_brief(item, attendees) -> dict:
    return {
        "subject": item.Subject or "(no subject)",
        "start": local_datetime_str(item.Start),
        "end": local_datetime_str(item.End),
        "recurring": bool(item.IsRecurring),
        "attendees": attendees,
        "entry_id": item.EntryID,
    }


@mcp.tool()
async def check_meeting_notifications(
    days_ahead: int = 60,
    account: str = "",
) -> str:
    """Find meetings whose attendees may not have been told something.

    Read-only safety check, e.g. for a daily wrap-up:

    - unsent_invitations: upcoming meetings you organize, with attendees,
      whose invitation was never sent (saved by an agent while sending is
      disabled, or never sent from Outlook). The attendees do not know
      about them.
    - deleted_without_cancellation: meetings you organized whose
      invitation was sent, which are now in Deleted Items without having
      been cancelled (no cancellation in Sent Items) and which have not
      ended yet. The attendees still have them in their calendars.

    Limitations: changes to an already-sent meeting whose update was not
    sent (e.g. attendees added later) are not detected, and a cancellation
    of one occurrence counts as cancelling a deleted series.

    Args:
        days_ahead: How far ahead to look for unsent invitations. Default
            60 days. Meetings that have already ended are ignored.
        account: Optional. Account display name (or substring).
            Default: primary account.

    Returns:
        JSON with both lists (empty lists mean nothing to warn about).
    """
    def _check(outlook, namespace, days_ahead, account):
        store = _require_store(namespace, account)
        now = datetime.now()
        horizon = now + timedelta(days=max(1, days_ahead))
        me = set()
        try:
            cu = namespace.CurrentUser
            me.add((cu.Address or "").lower())
            try:
                me.add(cu.AddressEntry.GetExchangeUser().PrimarySmtpAddress.lower())
            except Exception:
                pass
        except Exception:
            pass
        me.discard("")

        # 1. Upcoming organized meetings never sent
        unsent = []
        cal_items = store.GetDefaultFolder(OL_FOLDER_CALENDAR).Items.Restrict(
            "[MeetingStatus] = 1")
        for i in range(1, cal_items.Count + 1):
            it = cal_items.Item(i)
            try:
                if _series_end(it) < now:
                    continue
                if not it.IsRecurring and it.Start.replace(tzinfo=None) > horizon:
                    continue
                attendees = _other_attendees(it, me)
                if attendees and not _invitations_sent(it):
                    unsent.append(_meeting_brief(it, attendees))
            except Exception:
                continue

        # 2. Organized, invited meetings deleted without a cancellation
        cancelled_ids = set()
        sent = store.GetDefaultFolder(_OL_FOLDER_SENT).Items.Restrict(
            "@SQL=\"http://schemas.microsoft.com/mapi/proptag/0x001A001F\" "
            "LIKE 'IPM.Schedule.Meeting.Canceled%'")
        for i in range(1, sent.Count + 1):
            gid = _clean_global_id(sent.Item(i))
            if gid:
                cancelled_ids.add(gid)
        deleted_problems = []
        deleted = store.GetDefaultFolder(_OL_FOLDER_DELETED).Items.Restrict(
            "@SQL=\"http://schemas.microsoft.com/mapi/proptag/0x001A001F\" "
            "LIKE 'IPM.Appointment%'")
        for i in range(1, deleted.Count + 1):
            it = deleted.Item(i)
            try:
                if it.MeetingStatus != OL_MEETING:
                    continue  # appointment, received, or already cancelled
                if _series_end(it) < now:
                    continue
                if not _invitations_sent(it):
                    continue  # nobody was invited
                if _clean_global_id(it) in cancelled_ids:
                    continue
                attendees = _other_attendees(it, me)
                if attendees:
                    deleted_problems.append(_meeting_brief(it, attendees))
            except Exception:
                continue

        key = lambda m: m["start"] or ""
        return json.dumps({
            "checked_at": now.strftime("%Y-%m-%d %H:%M"),
            "unsent_invitations": sorted(unsent, key=key),
            "deleted_without_cancellation": sorted(deleted_problems, key=key),
        }, indent=2, default=str)

    try:
        return await bridge.call(_check, days_ahead, account)
    except Exception as e:
        return f"Error checking meeting notifications: {format_com_error(e)}"


# =====================================================================
# TASK TOOLS
# =====================================================================

@mcp.tool()
async def list_tasks(
    include_completed: bool = False,
    count: int = 20,
    account: str = "",
) -> str:
    """List tasks from the Outlook Tasks folder.

    Returns a JSON array of task summaries sorted by due date. Each task
    includes entry_id, subject, status, percent_complete, due_date,
    importance, and categories.

    Args:
        include_completed: If true, include completed tasks. Default false
            (only pending/in-progress tasks).
        count: Maximum number of tasks to return. Default 20.
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON array of task summary objects.
    """
    def _list(outlook, namespace, include_completed, count, account):
        count = min(max(1, count), 200)
        store = _require_store(namespace, account)
        folder = store.GetDefaultFolder(OL_FOLDER_TASKS)
        items = folder.Items
        items.Sort("[DueDate]")

        if not include_completed:
            items = items.Restrict("[Complete] = False")

        results = []
        limit = min(count, items.Count)
        for i in range(limit):
            try:
                results.append(format_task_summary(items.Item(i + 1)))
            except Exception:
                continue
        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list, include_completed, count, account)
    except Exception as e:
        return f"Error listing tasks: {format_com_error(e)}"


@mcp.tool()
async def get_task(entry_id: str, account: str = "") -> str:
    """Read the full details of a specific task.

    Args:
        entry_id: The unique Outlook EntryID of the task.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON object with full task details including body.
    """
    def _get(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        return json.dumps(format_task_full(item), indent=2, default=str)

    try:
        return await bridge.call(_get, entry_id, account)
    except Exception as e:
        return f"Error reading task: {format_com_error(e)}"


@mcp.tool()
async def create_task(
    subject: str,
    body: str = "",
    due_date: str = "",
    importance: str = "normal",
    reminder_minutes: int = 0,
    attachments: list[str] | str | None = None,
    private: bool = False,
    categories: list[str] | str | None = None,
    account: str = "",
) -> str:
    """Create a new task in Outlook.

    Args:
        subject: The task title.
        body: Optional. Task description or notes.
        due_date: Optional. Due date in ISO 8601 format (e.g. "2026-03-01").
        importance: Optional. "low", "normal" (default), or "high".
        reminder_minutes: Optional. Minutes before due date to remind.
            Default 0 (no reminder).
        attachments: Optional. File paths to attach (list, or one string
            separated by semicolons; Windows paths or WSL paths such as
            /mnt/c/... or /home/...).
        private: Mark the task private: hidden from people you share the task list with.
        categories: Optional. Outlook colour categories for the task, e.g.
            "Teaching" or ["Lab", "Masters thesis"]. Must be existing
            category names (list_categories); matched case-insensitively.
        account: Optional. Account display name (or substring) to create
            the task in. Default: primary account.

    Returns:
        Confirmation with task subject and entry_id.
    """
    def _create(outlook, namespace, subject, body, due_date, importance,
                reminder_minutes, attachments, private, categories, account):
        if categories is not None:
            _resolve_categories(namespace, categories)  # validate first
        task = outlook.CreateItem(OL_TASK_ITEM)
        # Move to correct store's tasks folder if account specified
        if account:
            store = _require_store(namespace, account)
            tasks_folder = store.GetDefaultFolder(OL_FOLDER_TASKS)
            task.Move(tasks_folder)
            task = namespace.GetItemFromID(task.EntryID)
        task.Subject = subject
        if body:
            task.Body = body
        if due_date:
            task.DueDate = due_date
        imp_map = {"low": 0, "normal": 1, "high": 2}
        task.Importance = imp_map.get(importance.lower(), 1)
        if reminder_minutes > 0:
            task.ReminderSet = True
            task.ReminderMinutesBeforeStart = reminder_minutes
        else:
            task.ReminderSet = False
        _apply_private_and_categories(namespace, task, private or None, categories)
        add_files(task, attachments)
        task.Save()
        return json.dumps({
            "status": "created",
            "subject": task.Subject,
            "entry_id": task.EntryID,
            "due_date": local_datetime_str(task.DueDate) if due_date else None,
            "attachments": list_attachment_infos(task),
        }, indent=2, default=str)

    try:
        return await bridge.call(
            _create, subject, body, due_date, importance, reminder_minutes,
            attachments, private, categories, account,
        )
    except Exception as e:
        return f"Error creating task: {format_com_error(e)}"


@mcp.tool()
async def complete_task(entry_id: str, account: str = "") -> str:
    """Mark a task as complete.

    Sets the task status to complete and percent to 100%.

    Args:
        entry_id: The unique Outlook EntryID of the task.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation with the task subject.
    """
    def _complete(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _OL_CLASS_TASK, "task item"):
            return err
        item.Status = OL_TASK_COMPLETE
        item.PercentComplete = 100
        item.Save()
        return f"Task completed: '{item.Subject}'"

    try:
        return await bridge.call(_complete, entry_id, account)
    except Exception as e:
        return f"Error completing task: {format_com_error(e)}"


@mcp.tool()
async def delete_task(entry_id: str, account: str = "") -> str:
    """Delete a task from Outlook.

    Args:
        entry_id: The unique Outlook EntryID of the task to delete.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation with the task subject.
    """
    def _delete(outlook, namespace, entry_id, account):
        if account:
            store = _require_store(namespace, account)
            item = namespace.GetItemFromID(entry_id, store.StoreID)
        else:
            item = namespace.GetItemFromID(entry_id)
        if err := _check_item_class(item, _OL_CLASS_TASK, "task item"):
            return err
        subject = item.Subject
        item.Delete()
        return f"Task deleted: '{subject}'"

    try:
        return await bridge.call(_delete, entry_id, account)
    except Exception as e:
        return f"Error deleting task: {format_com_error(e)}"


# =====================================================================
# ATTACHMENT TOOLS
# =====================================================================

@mcp.tool()
async def list_attachments(
    entry_id: str,
    include_inline: bool = True,
    account: str = "",
) -> str:
    """List the attachments of an email, draft, calendar event or task.

    Outlook-internal entries are left out: a recurring meeting stores each
    changed occurrence as a hidden "Untitled.msg" attachment on the series,
    and those are not real attachments. Inline images (signature logos,
    pasted pictures) are listed with "inline": true.

    Args:
        entry_id: The EntryID of the item (from list_emails, read_email,
            list_events, get_event, list_tasks, create_draft, ...). For an
            occurrence of a recurring event, the series' attachments are
            shown.
        include_inline: Include inline images. Default true.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON array: index (use with save_attachment/remove_attachment),
        filename, size, type ("file", "outlook_item", "link", ...), inline.
    """
    def _list(outlook, namespace, entry_id, include_inline, account):
        item = _get_item(namespace, entry_id, account)
        return json.dumps(
            list_attachment_infos(item, include_inline=include_inline),
            indent=2, default=str,
        )

    try:
        return await bridge.call(_list, entry_id, include_inline, account)
    except Exception as e:
        return f"Error listing attachments: {format_com_error(e)}"


@mcp.tool()
async def save_attachment(
    entry_id: str,
    attachment_index: int = 0,
    filename: str = "",
    save_directory: str = "",
    account: str = "",
) -> str:
    """Save an attachment of an email, event or task to disk.

    Choose the attachment by filename (exact, or a unique part of it) or by
    the index list_attachments gives. With neither, the first real
    attachment is saved. An existing file is never overwritten: a numbered
    name ("report (2).pdf") is used instead.

    Args:
        entry_id: The EntryID of the item containing the attachment.
        attachment_index: Optional. Index from list_attachments.
        filename: Optional. Attachment filename (or unique part of it).
        save_directory: Directory to save into: a Windows path or a WSL
            path (/mnt/c/..., /home/...). Created if missing. Default: the
            user's Downloads folder.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON with the saved path (and the same path as seen from WSL).
    """
    def _save(outlook, namespace, entry_id, attachment_index, filename,
              save_directory, account):
        item = _get_item(namespace, entry_id, account)
        if not filename and not attachment_index:
            infos = list_attachment_infos(item, include_inline=False) or \
                list_attachment_infos(item, include_inline=True)
            if not infos:
                return "Error: this item has no attachments."
            attachment_index = infos[0]["index"]
        try:
            idx, info = find_attachment(item, attachment_index, filename)
        except LookupError as e:
            return f"Error: {e}"
        att = item.Attachments.Item(idx)
        if att.Type == OL_BY_REFERENCE:
            return json.dumps({
                "status": "not_saved",
                "reason": "This attachment is a link, not a file.",
                "filename": info["filename"],
                "link": info.get("link", ""),
            }, indent=2)

        if save_directory:
            save_directory = resolve_windows_path(
                save_directory, must_exist=False, want_dir=True)
        else:
            save_directory = os.path.join(os.path.expanduser("~"), "Downloads")
        save_directory = os.path.realpath(save_directory)
        os.makedirs(save_directory, exist_ok=True)

        # Strip path separators and dangerous characters from filename
        safe_name = os.path.basename(info["filename"] or "")
        safe_name = re.sub(r'[^\w\.\-_ ()]', '_', safe_name).strip()
        if not safe_name or safe_name.strip(".") == "":
            safe_name = "attachment"

        save_path = unique_path(save_directory, safe_name)
        # Ensure final path is still inside the intended directory
        if os.path.dirname(os.path.realpath(save_path)) != save_directory:
            return "Error: Attachment filename would escape the target directory."

        att.SaveAsFile(save_path)
        return json.dumps({
            "status": "saved",
            "filename": os.path.basename(save_path),
            "path": save_path,
            "wsl_path": to_wsl_path(save_path),
            "size": os.path.getsize(save_path),
        }, indent=2, default=str)

    try:
        return await bridge.call(_save, entry_id, attachment_index, filename,
                                 save_directory, account)
    except Exception as e:
        return f"Error saving attachment: {format_com_error(e)}"


@mcp.tool()
async def add_attachments(
    entry_id: str,
    file_paths: list[str] | str,
    account: str = "",
) -> str:
    """Attach files to an unsent draft, a calendar event or a task.

    Works on drafts (from create_draft, reply_draft or the Drafts folder),
    appointments/meetings and tasks. Received or sent emails cannot be
    changed. For a meeting with attendees the files are saved on your
    calendar only; attendees get them when you send the update in Outlook.

    Args:
        entry_id: EntryID of the draft, event or task.
        file_paths: Files to attach — a list, or one string separated by
            semicolons. Windows paths (C:\\...) or WSL paths (/mnt/c/...,
            /home/...). Nothing is attached unless every file is found.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON with the files added and the item's attachments afterwards.
    """
    def _add(outlook, namespace, entry_id, file_paths, account):
        item = _get_item(namespace, entry_id, account)
        if err := _check_editable_attachment_target(item):
            return err
        added = add_files(item, file_paths)
        if not added:
            return "Error: no file paths given."
        item.Save()
        return json.dumps({
            "status": "attached",
            "added": added,
            "attachments": list_attachment_infos(item, include_inline=False),
        }, indent=2, default=str)

    try:
        return await bridge.call(_add, entry_id, file_paths, account)
    except Exception as e:
        return f"Error adding attachments: {format_com_error(e)}"


@mcp.tool()
async def remove_attachment(
    entry_id: str,
    attachment: str,
    account: str = "",
) -> str:
    """Remove attachments from an unsent draft, a calendar event or a task.

    Args:
        entry_id: EntryID of the draft, event or task.
        attachment: Which attachment(s): a filename (or unique part of one),
            or an index from list_attachments. Several can be given
            separated by semicolons.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        JSON with the removed filenames and the attachments left.
    """
    def _remove(outlook, namespace, entry_id, attachment, account):
        item = _get_item(namespace, entry_id, account)
        if err := _check_editable_attachment_target(item):
            return err
        try:
            removed = _remove_attachment_specs(item, attachment)
        except LookupError as e:
            return f"Error: {e}"
        item.Save()
        return json.dumps({
            "status": "removed",
            "removed": removed,
            "attachments": list_attachment_infos(item, include_inline=False),
        }, indent=2, default=str)

    try:
        return await bridge.call(_remove, entry_id, attachment, account)
    except Exception as e:
        return f"Error removing attachment: {format_com_error(e)}"


# =====================================================================
# CATEGORY TOOLS
# =====================================================================

@mcp.tool()
async def list_categories(account: str = "") -> str:
    """List the Outlook colour categories (e.g. "Teaching", "Lab").

    These are the names accepted by `categories` on create_event,
    create_meeting, update_event, create_task and set_category, and by the
    `category` filter of list_events/search_events.

    Args:
        account: Optional. Accepted for consistency; categories are
            profile-wide.

    Returns:
        JSON array of {name, color, color_index}.
    """
    def _list(outlook, namespace, account):
        results = []
        for i in range(namespace.Categories.Count):
            cat = namespace.Categories.Item(i + 1)
            results.append({
                "name": cat.Name,
                "color": _CATEGORY_COLOR_NAMES.get(cat.Color, str(cat.Color)),
                "color_index": cat.Color,
            })
        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list, account)
    except Exception as e:
        return f"Error listing categories: {format_com_error(e)}"


@mcp.tool()
async def set_category(
    entry_id: str,
    categories: list[str] | str,
    mode: str = "replace",
    account: str = "",
) -> str:
    """Set the colour categories of an email, event or task.

    Args:
        entry_id: The EntryID of the item. For an occurrence of a recurring
            event this is the series, so the whole series changes.
        categories: Category name(s): "Teaching", "Lab, Teaching" or a list.
            Existing categories only (list_categories), matched
            case-insensitively. With mode "replace", "" clears all.
        mode: "replace" (default) sets exactly these; "add" keeps the
            current ones and adds these; "remove" removes these.
        account: Optional. Account display name (or substring). Only needed
            if entry_id is ambiguous across stores.

    Returns:
        Confirmation with the item subject and its categories afterwards.
    """
    def _set(outlook, namespace, entry_id, categories, mode, account):
        mode = (mode or "replace").lower().strip()
        if mode not in ("replace", "add", "remove"):
            return "Error: mode must be 'replace', 'add' or 'remove'."
        item = _get_item(namespace, entry_id, account)
        current = _split_categories(item.Categories or "")
        given = _split_categories(categories)
        if mode == "replace":
            new = given
        elif mode == "add":
            new = current + [g for g in given
                             if g.lower() not in {c.lower() for c in current}]
        else:
            drop = {g.lower() for g in given}
            new = [c for c in current if c.lower() not in drop]
        # validate only names being introduced; existing ones stay as-is
        if mode != "remove":
            _resolve_categories(namespace, given)
        sep = _list_separator() + " "
        if mode == "remove":
            item.Categories = sep.join(new)
        else:
            item.Categories = _resolve_categories(namespace, new) if new else ""
        item.Save()
        return (
            f"Categories on '{item.Subject}': "
            f"'{item.Categories or '(none)'}'"
        )

    try:
        return await bridge.call(_set, entry_id, categories, mode, account)
    except Exception as e:
        return f"Error setting categories: {format_com_error(e)}"


# =====================================================================
# RULES TOOLS
# =====================================================================

@mcp.tool()
async def list_rules(account: str = "") -> str:
    """List all mail rules in Outlook.

    Returns the configured inbox rules with their names and enabled status.

    Args:
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON array of rule objects with name, enabled status, and index.
    """
    def _list(outlook, namespace, account):
        store = _require_store(namespace, account)
        rules = store.GetRules()
        results = []
        for i in range(rules.Count):
            rule = rules.Item(i + 1)
            results.append({
                "index": i + 1,
                "name": rule.Name,
                "enabled": bool(rule.Enabled),
            })
        return json.dumps(results, indent=2, default=str)

    try:
        return await bridge.call(_list, account)
    except Exception as e:
        return f"Error listing rules: {format_com_error(e)}"


@mcp.tool()
async def toggle_rule(
    rule_name: str,
    enabled: bool,
    account: str = "",
) -> str:
    """Enable or disable a mail rule by name.

    CAUTION: This modifies live mail rules immediately. Confirm the rule name
    with list_rules before calling.

    Args:
        rule_name: The exact name of the rule to toggle. Use list_rules
            to see available rule names.
        enabled: True to enable the rule, False to disable it.
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        Confirmation with the rule name and new status.
    """
    def _toggle(outlook, namespace, rule_name, enabled, account):
        store = _require_store(namespace, account)
        rules = store.GetRules()
        for i in range(rules.Count):
            rule = rules.Item(i + 1)
            if rule.Name == rule_name:
                logger.warning(
                    "toggle_rule: setting rule '%s' enabled=%s", rule_name, enabled
                )
                rule.Enabled = enabled
                rules.Save()
                status = "enabled" if enabled else "disabled"
                return f"Rule '{rule_name}' {status}"
        return f"Error: Rule '{rule_name}' not found. Use list_rules to see available rules."

    try:
        return await bridge.call(_toggle, rule_name, enabled, account)
    except Exception as e:
        return f"Error toggling rule: {format_com_error(e)}"


# =====================================================================
# OUT OF OFFICE TOOLS
# =====================================================================

@mcp.tool()
async def get_out_of_office(account: str = "") -> str:
    """Check the current Out of Office (auto-reply) status.

    Returns whether Out of Office is currently enabled.

    Args:
        account: Optional. Account display name (or substring) to target.
            Default: primary account. Use list_accounts to see available accounts.

    Returns:
        JSON object with the OOF status.
    """
    def _get(outlook, namespace, account):
        store = _require_store(namespace, account)
        try:
            prop_tag = "http://schemas.microsoft.com/mapi/proptag/0x661D000B"
            oof_state = store.PropertyAccessor.GetProperty(prop_tag)
            return json.dumps({
                "out_of_office": bool(oof_state),
                "status": "on" if oof_state else "off",
            }, indent=2)
        except Exception:
            return json.dumps({
                "out_of_office": None,
                "status": "unknown",
                "note": "Could not read OOF property. Check Outlook settings directly.",
            }, indent=2)

    try:
        return await bridge.call(_get, account)
    except Exception as e:
        return f"Error checking OOF status: {format_com_error(e)}"


# =====================================================================
# Entry point
# =====================================================================

def main():
    logger.info("Starting Outlook Desktop MCP server...")
    bridge.start()
    logger.info("COM bridge ready. Starting MCP stdio transport...")
    try:
        mcp.run(transport="stdio")
    finally:
        bridge.stop()


if __name__ == "__main__":
    main()
